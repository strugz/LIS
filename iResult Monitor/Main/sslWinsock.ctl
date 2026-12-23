VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.UserControl SSLWinsock 
   CanGetFocus     =   0   'False
   ClientHeight    =   1980
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1890
   InvisibleAtRuntime=   -1  'True
   ScaleHeight     =   1980
   ScaleWidth      =   1890
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   3000
      Left            =   840
      Top             =   1080
   End
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   360
      Top             =   1080
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
End
Attribute VB_Name = "SSLWinsock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
''''''''
'
'   This is an SSL Winsock user control by butch_18445. By far, the best VB coder I know.
'
''''''''


Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" (ByRef phProv As Long, ByVal pszContainer As String, ByVal pszProvider As String, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32.dll" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptCreateHash Lib "advapi32.dll" (ByVal hProv As Long, ByVal Algid As Long, ByVal hSessionKey As Long, ByVal dwFlags As Long, ByRef phHash As Long) As Long
Private Declare Function CryptHashData Lib "advapi32.dll" (ByVal hHash As Long, ByVal pbData As String, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGetHashParam Lib "advapi32.dll" (ByVal hHash As Long, ByVal dwParam As Long, ByVal pbData As String, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As Long) As Long
Private Declare Function CryptDeriveKey Lib "advapi32.dll" (ByVal hProv As Long, ByVal Algid As Long, ByVal hBaseData As Long, ByVal dwFlags As Long, ByRef hSessionKey As Long) As Long
Private Declare Function CryptEncrypt Lib "advapi32.dll" (ByVal hSessionKey As Long, ByVal hHash As Long, ByVal Final As Long, ByVal dwFlags As Long, ByVal pbData As String, ByRef pdwDataLen As Long, ByVal dwBufLen As Long) As Long
Private Declare Function CryptDecrypt Lib "advapi32.dll" (ByVal hSessionKey As Long, ByVal hHash As Long, ByVal Final As Long, ByVal dwFlags As Long, ByVal pbData As String, ByRef pdwDataLen As Long) As Long
Private Declare Function CryptDestroyKey Lib "advapi32.dll" (ByVal hSessionKey As Long) As Long
Private Declare Function CryptImportKey Lib "advapi32.dll" (ByVal hProv As Long, ByVal pbData As String, ByVal dwDataLen As Long, ByVal hPubKey As Long, ByVal dwFlags As Long, ByRef phKey As Long) As Long
Private Declare Function CryptExportKey Lib "advapi32.dll" (ByVal hSessionKey As Long, ByVal hExpKey As Long, ByVal dwBlobType As Long, ByVal dwFlags As Long, ByVal pbData As String, ByRef pdwDataLen As Long) As Long
Private Declare Function CryptGenRandom Lib "advapi32.dll" (ByVal hProv As Long, ByVal dwLen As Long, ByVal pbBuffer As String) As Long

'CryptoAPI Constants
Private Const SERVICE_PROVIDER As String = "Microsoft Enhanced Cryptographic Provider v1.0" & vbNullChar
Private Const KEY_CONTAINER As String = "GCN SSL Container" & vbNullChar
Private Const PROV_RSA_FULL As Long = 1
Private Const CRYPT_NEWKEYSET As Long = 8
Private Const CRYPT_EXPORTABLE As Long = 1
Private Const CALG_MD5 As Long = 32771
Private Const CALG_RC4 As Long = 26625
Private Const HP_HASHVAL As Long = 2
Private Const SIMPLEBLOB As Long = 1
Private Const GEN_KEY_BITS As Long = &H800000

'Class Variables
Dim hCryptProv As Long
Dim hClientWriteKey As Long
Dim hClientReadKey As Long
Dim hMasterKey As Long
Dim lngType As Long



'Variables for Parsing
Private Layer As Integer
Private InBuffer As String
Private Processing As Boolean
Private SeekLen As Integer
Dim i As Long

' Added by Seth Taylor 2005-02-22 to buffer incoming data
Private DataBuffer As String

'Encryption Keys
Private MASTER_KEY As String
Private CLIENT_READ_KEY As String
Private CLIENT_WRITE_KEY As String

'Server Attributes
Private private_KEY As String
Private ENCODED_CERT As String
Private CONNECTION_ID As String

'Counters
Private SEND_SEQUENCE_NUMBER As Double
Private RECV_SEQUENCE_NUMBER As Double

'Hand Shake Variables
Private CLIENT_HELLO   As String
Private CHALLENGE_DATA As String

Private m_RemoteHost   As String, _
        m_RemotePort   As String, _
        m_State        As Connection_State
        
Private ProxyState     As Integer

Public Event SSLConnect()
Public Event SSLDataArrival(Data As String)
Public Event SSLClose()
Public Event SSLError(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)

Public Enum Connection_State

    SSL_CLOSED
    SSL_CONNECTING
    SSL_CONNECTED
    SSL_ERROR

End Enum

Public Property Get RemoteHost() As String

    RemoteHost = m_RemoteHost

End Property

Public Property Let RemoteHost(Host As String)

    m_RemoteHost = Host

End Property

Public Property Get RemotePort() As String

    RemotePort = m_RemotePort

End Property

Public Property Let RemotePort(Port As String)

    m_RemotePort = Port

End Property

Public Property Get State() As Connection_State

    State = m_State

End Property

Public Property Let State(St As Connection_State)

    m_State = St

End Property

Private Sub Timer1_Timer()

    Winsock1.Close
    RaiseEvent SSLDataArrival("Proxy Timeout")
    RaiseEvent SSLClose
    Timer1.Enabled = False

End Sub

Private Sub UserControl_Initialize()

    'Initiate Secure Session
    Dim lngReturnValue As Long
    Dim TheAnswer As Long
    
    lngReturnValue = CryptAcquireContext(hCryptProv, KEY_CONTAINER, SERVICE_PROVIDER, PROV_RSA_FULL, CRYPT_NEWKEYSET) 'try to make a new key container
    
    If lngReturnValue = 0 Then
        lngReturnValue = CryptAcquireContext(hCryptProv, KEY_CONTAINER, SERVICE_PROVIDER, PROV_RSA_FULL, 0) 'try to get a handle to a key container that already exists, and if it fails...
        If lngReturnValue = 0 Then TheAnswer = MsgBox("GCN has detected that you do not have the required High Encryption Pack installed." & vbCrLf & "Would like to download this pack from Microsoft's website?", 16 + vbYesNo)
    End If
    
    If TheAnswer = vbYes Then
        Call Shell("START http://www.microsoft.com/windows/ie/downloads/recommended/128bit/default.asp", vbHide)
        'Form1.Winsock1_Close
    End If
    
    If TheAnswer = vbNo Then
        'Form1.Winsock1_Close
    End If

End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)

    m_State = PropBag.ReadProperty("State", SSL_CLOSED)
    m_RemoteHost = PropBag.ReadProperty("RemoteHost", "")
    m_RemotePort = PropBag.ReadProperty("RemotePort", "443")

End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)

    Call PropBag.WriteProperty("State", m_State, SSL_CLOSED)
    Call PropBag.WriteProperty("RemoteHost", m_RemoteHost, "")
    Call PropBag.WriteProperty("RemotePort", m_RemotePort, "443")

End Sub

Private Sub UserControl_Resize()

    On Error Resume Next

    UserControl.Height = 420
    UserControl.Width = 420

End Sub

Public Sub SSL_Connect(Optional Host, Optional Proxy, Optional Port = 443)

    If IsMissing(Host) = False Then m_RemoteHost = Host
    
    m_RemotePort = Port

    If IsMissing(Proxy) = False Then

        ProxyState = 1
        Timer1.Enabled = True
        
        Winsock1.Close
        Winsock1.Connect Split(Proxy, ":")(0), Split(Proxy, ":")(1)

    Else
    
        ProxyState = -1
        
        Winsock1.Close
        Winsock1.Connect m_RemoteHost, Port
        
    End If
    
    Me.State = SSL_CONNECTING

End Sub

Public Sub SSL_SendData(Data)

    Call SSLSend(Winsock1, Data & vbCrLf)

End Sub

Public Sub SSL_Close()

    Winsock1_Close

End Sub

Private Sub Winsock1_Close()

    Me.State = SSL_CLOSED
    RaiseEvent SSLClose
    
    Winsock1.Close

    If Layer = 3 Then
        Layer = 4
        Call Winsock1_DataArrival(0)
    End If
    Layer = 0
    
End Sub

Private Sub Winsock1_Connect()

    If ProxyState = 1 Then
    
        Timer1.Enabled = False
        Winsock1.SendData "CONNECT " & m_RemoteHost & ":" & m_RemotePort & " HTTP/1.1" & vbCrLf & vbCrLf
        Timer1.Enabled = True
        
    Else
    
        Processing = False
        Call SendClientHello(Winsock1)
        
    End If '

End Sub

Private Sub Winsock1_DataArrival(ByVal bytesTotal As Long)

    Dim TheData As String
    Dim Response As String
    Response = ""

    If ProxyState = 1 Then
    
        Timer1.Enabled = False
        Winsock1.GetData TheData
        
        If Mid(TheData, 10, 3) = "200" Then
            
            ProxyState = -1
            
            Processing = False
            Call SendClientHello(Winsock1)
            
        Else
        
            RaiseEvent SSLDataArrival("Bad Proxy")
            RaiseEvent SSLClose
            Winsock1.Close
            
        End If
    
    Else
    
        ' Buffer incoming data while connection is open or being opened
        If Layer < 4 Then
            Call Winsock1.GetData(TheData, vbString, bytesTotal)
            DataBuffer = DataBuffer & TheData
        End If
        
        If Layer = 3 Then
            ' Download complete response before processing
            Exit Sub
        End If
        
        'Parse each SSL Record
        Do
        
            If SeekLen = 0 Then
                If Len(DataBuffer) >= 2 Then
                    TheData = GetBufferDataPart(2)
                    SeekLen = BytesToLen(TheData)
                Else
                    Exit Sub
                End If
            End If
            
            If Len(DataBuffer) >= SeekLen Then
                TheData = GetBufferDataPart(SeekLen)
            Else
                Exit Sub
            End If
            
            
            Select Case Layer
                Case 0:
                    ENCODED_CERT = Mid(TheData, 12, BytesToLen(Mid(TheData, 6, 2)))
                    CONNECTION_ID = Right(TheData, BytesToLen(Mid(TheData, 10, 2)))
                    Call IncrementRecv
                    Call SendMasterKey(Winsock1)
                Case 1:
                    TheData = RC4_Decrypt(TheData)
                    If Right(TheData, Len(CHALLENGE_DATA)) = CHALLENGE_DATA Then
                        If VerifyMAC(TheData) Then
                            Call SendClientFinish(Winsock1)
                        Else
                            ' SSL Error -- send SSL error to server
                        RaiseEvent SSLError(1260, "Invalid MAC data ... aborting connection.", 0, "", "", 0, False)
                            Winsock1.Close
                        End If
                    Else
                        ' SSL Error -- send SSL error to server
                        RaiseEvent SSLError(1261, "Invalid Challenge data ... aborting connection.", 0, "", "", 0, False)
                        Winsock1.Close
                    End If
                 Case 2:
                    TheData = RC4_Decrypt(TheData)
                    If VerifyMAC(TheData) = False Then
                        ' SSL Error -- send SSL error to server
                        RaiseEvent SSLError(1262, "Invalid MAC data ... aborting connection.", 0, "", "", 0, False)
                        Winsock1.Close
                    End If
                    Layer = 3
                    Me.State = SSL_CONNECTED
                    RaiseEvent SSLConnect
                 Case 3:
                    ' Do nothing while buffer is filled ... wait for connection to close
                 Case 4:
                    TheData = RC4_Decrypt(TheData)
                    If VerifyMAC(TheData) Then
                        Response = Response & Mid(TheData, 17)
                    Else
                        ' SSL Error -- data is corrupt and must be discarded
                        RaiseEvent SSLError(1263, "Invalid MAC data ... Data discarded.", 0, "", "", 0, False)
                        Layer = 0
                        DataBuffer = ""
                        Response = ""
                        Exit Sub
                    End If
            End Select
        
            SeekLen = 0
    
        Loop Until Len(DataBuffer) = 0
        
        If Layer = 4 Then
            Layer = 0
            RaiseEvent SSLDataArrival(Response)
            'Response = entire source
        End If
        
    End If

End Sub

Private Sub Winsock1_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)

    Me.State = SSL_ERROR
    RaiseEvent SSLError(Number, Description, Scode, Source, HelpFile, HelpContext, CancelDisplay)

    Winsock1_Close

End Sub


Private Function GetBufferDataPart(ByVal Length As Long) As String
    Dim L As Long
    L = Len(DataBuffer)
    If Length > L Then
        ' Error ... ?
        Length = L
        GetBufferDataPart = Left(DataBuffer, L)
    Else
        GetBufferDataPart = Left(DataBuffer, Length)
    End If
    If Length = L Then
        DataBuffer = ""
    Else
        DataBuffer = Mid(DataBuffer, Length + 1)
    End If
End Function


Private Sub CertToprivateKey()

    'Create CryptoAPI Blob from Certificate
    Const lPbkLen As Long = 1024
    Dim lOffset As Long
    Dim lStart As Long
    Dim sBlkLen As String
    Dim sRevKey As String
    Dim ASNStart As Long
    Dim ASNKEY As String

    lOffset = CLng(lPbkLen \ 8)
    lStart = 5 + (lOffset \ 128) * 2

    ASNStart = InStr(1, ENCODED_CERT, Chr(48) & Chr(129) & Chr(137) & Chr(2) & Chr(129) & Chr(129) & Chr(0)) + lStart
    ASNKEY = Mid(ENCODED_CERT, ASNStart, 128)

    sRevKey = ReverseString(ASNKEY)

    sBlkLen = CStr(Hex(lPbkLen \ 256))
    If Len(sBlkLen) = 1 Then sBlkLen = "0" & sBlkLen

    private_KEY = (HexToBin( _
            "06020000" & _
            "00A40000" & _
            "52534131" & _
            "00" & sBlkLen & "0000" & _
            "01000100") & sRevKey)

End Sub

Private Function VerifyMAC(ByVal DecryptedRecord As String) As Boolean

    'Verify the Message Authentication Code
    Dim PrependedMAC As String
    Dim RecordData As String
    Dim CalculatedMAC As String
    
    PrependedMAC = Mid(DecryptedRecord, 1, 16)
    RecordData = Mid(DecryptedRecord, 17)
    
    CalculatedMAC = MD5_Hash(CLIENT_READ_KEY & RecordData & RecvSequence)
    
    Call IncrementRecv

    If CalculatedMAC = PrependedMAC Then
        VerifyMAC = True
    Else
        VerifyMAC = False
    End If

End Function

Private Function SendSequence() As String

    'Convert Send Counter to a String
    Dim TempString As String
    Dim TempSequence As Double
    Dim TempByte As Double
    
    TempSequence = SEND_SEQUENCE_NUMBER
    
    For i = 1 To 4
        TempByte = 256 * ((TempSequence / 256) - Int(TempSequence / 256))
        TempSequence = Int(TempSequence / 256)
        TempString = Chr(TempByte) & TempString
    Next
    
    SendSequence = TempString

End Function

Private Function RecvSequence() As String

    'Convert Receive Counter to a String
    Dim TempString As String
    Dim TempSequence As Double
    Dim TempByte As Double
    
    TempSequence = RECV_SEQUENCE_NUMBER
    
    For i = 1 To 4
        TempByte = 256 * ((TempSequence / 256) - Int(TempSequence / 256))
        TempSequence = Int(TempSequence / 256)
        TempString = Chr(TempByte) & TempString
    Next
    
    RecvSequence = TempString

End Function

Private Sub SendClientHello(ByRef Socket As Winsock)

    'Send Client Hello
    Layer = 0
    
    Call GenerateRandomBytes(16, CHALLENGE_DATA)
    
    SEND_SEQUENCE_NUMBER = 0
    RECV_SEQUENCE_NUMBER = 0
    
    CLIENT_HELLO = Chr(1) & _
                    Chr(0) & Chr(2) & _
                    Chr(0) & Chr(3) & _
                    Chr(0) & Chr(0) & _
                    Chr(0) & Chr(Len(CHALLENGE_DATA)) & _
                    Chr(1) & Chr(0) & Chr(128) & _
                    CHALLENGE_DATA

    If Socket.State = 7 Then Socket.SendData AddRecordHeader(CLIENT_HELLO)

End Sub

Private Sub SendMasterKey(ByRef Socket As Winsock)

    'Send Master Key
    Layer = 1
    
    Call GenerateRandomBytes(32, MASTER_KEY)

    Call CertToprivateKey

    Socket.SendData AddRecordHeader(Chr(2) & _
                                    Chr(1) & Chr(0) & Chr(128) & _
                                    Chr(0) & Chr(0) & _
                                    Chr(0) & Chr(128) & _
                                    Chr(0) & Chr(0) & _
                                    ExportKeyBlob(MASTER_KEY, CLIENT_READ_KEY, CLIENT_WRITE_KEY, CHALLENGE_DATA, CONNECTION_ID, private_KEY))

End Sub

Private Sub SendClientFinish(ByRef Socket As Winsock)

    'Send ClientFinished Message
    Layer = 2
    Call SSLSend(Socket, Chr(3) & CONNECTION_ID)

End Sub

Private Sub SSLSend(ByRef Socket As Winsock, ByVal Plaintext As String)

    'Send Plaintext as an Encrypted SSL Record
    Dim SSLRecord As String
    Dim OtherPart As String
    Dim SendAnother As Boolean

    If Len(Plaintext) > 32751 Then
        SendAnother = True
        OtherPart = Mid(Plaintext, 32752)
        Plaintext = Mid(Plaintext, 1, 32751)
    Else
        SendAnother = False
    End If
    
    SSLRecord = AddMACData(Plaintext)
    SSLRecord = RC4_Encrypt(SSLRecord)
    SSLRecord = AddRecordHeader(SSLRecord)
    
    Socket.SendData SSLRecord
    
    If SendAnother = True Then
        Call SSLSend(Socket, OtherPart)
    End If

End Sub

Private Function AddMACData(ByVal Plaintext As String) As String

    'Prepend MAC Data to the Plaintext
    AddMACData = MD5_Hash(CLIENT_WRITE_KEY & Plaintext & SendSequence) & Plaintext

End Function

Private Function AddRecordHeader(ByVal RecordData As String) As String

    'Prepend SLL Record Header to the Data Record
    Dim FirstChar As String
    Dim LastChar As String
    Dim TheLen As Long
        
    TheLen = Len(RecordData)
    
    FirstChar = Chr(128 + (TheLen \ 256))
    LastChar = Chr(TheLen Mod 256)

    AddRecordHeader = FirstChar & LastChar & RecordData
    
    Call IncrementSend

End Function

Private Sub IncrementSend()

    'Increment Counter for Each Record Sent
    SEND_SEQUENCE_NUMBER = SEND_SEQUENCE_NUMBER + 1
    If SEND_SEQUENCE_NUMBER = 4294967296# Then SEND_SEQUENCE_NUMBER = 0

End Sub

Private Sub IncrementRecv()

    'Increment Counter for Each Record Received
    RECV_SEQUENCE_NUMBER = RECV_SEQUENCE_NUMBER + 1
    If RECV_SEQUENCE_NUMBER = 4294967296# Then RECV_SEQUENCE_NUMBER = 0

End Sub

Private Function BytesToLen(ByVal TwoBytes As String) As Long

    'Convert Byte Pair to Packet Length
    Dim FirstByteVal As Long
    FirstByteVal = Asc(Left(TwoBytes, 1))
    If FirstByteVal >= 128 Then FirstByteVal = FirstByteVal - 128
    
    BytesToLen = 256 * FirstByteVal + Asc(Right(TwoBytes, 1))

End Function

Private Function HexToBin(ByVal HexString As String) As String

    'Convert a Hexadecimal String to characters
    Dim BinString As String
    For i = 1 To Len(HexString) Step 2
        BinString = BinString & Chr(Val("&H" & Mid(HexString, i, 2)))
    Next i
    HexToBin = BinString

End Function

Private Function ReverseString(ByVal TheString As String) As String

    'Reverse String
    Dim Reversed As String
    For i = Len(TheString) To 1 Step -1
        Reversed = Reversed & Mid(TheString, i, 1)
    Next i
    ReverseString = Reversed

End Function

Private Function ExportKeyBlob(ByRef StrMasterKey As String, ByRef StrReadKey As String, ByRef StrWriteKey As String, ByVal StrChallenge As String, ByVal StrConnectionID As String, ByVal StrprivateKey As String) As String

    'Create Keys and Return PKCS Block
    Dim lngReturnValue As Long
    Dim lngLength As Long
    Dim rgbBlob As String
    Dim hprivateKey As Long
    
    Call CreateKey(hMasterKey, StrMasterKey)
    StrMasterKey = MD5_Hash(StrMasterKey)
    
    Call CreateKey(hClientReadKey, StrMasterKey & "0" & StrChallenge & StrConnectionID)
    Call CreateKey(hClientWriteKey, StrMasterKey & "1" & StrChallenge & StrConnectionID)
    
    StrReadKey = MD5_Hash(StrMasterKey & "0" & StrChallenge & StrConnectionID)
    StrWriteKey = MD5_Hash(StrMasterKey & "1" & StrChallenge & StrConnectionID)

    lngReturnValue = CryptImportKey(hCryptProv, StrprivateKey, Len(StrprivateKey), 0, 0, hprivateKey)

    lngReturnValue = CryptExportKey(hMasterKey, hprivateKey, SIMPLEBLOB, 0, vbNull, lngLength)
    rgbBlob = String(lngLength, 0)
    lngReturnValue = CryptExportKey(hMasterKey, hprivateKey, SIMPLEBLOB, 0, rgbBlob, lngLength)
    
    If hprivateKey <> 0 Then CryptDestroyKey hprivateKey
    If hMasterKey <> 0 Then CryptDestroyKey hMasterKey

    ExportKeyBlob = ReverseString(Right(rgbBlob, 128))

End Function

Private Sub CreateKey(ByRef KeyName As Long, ByVal HashData As String)

    'Create a Session Key from a Hash
    Dim lngParams As Long
    Dim lngReturnValue As Long
    Dim lngHashLen As Long
    Dim hHash As Long
    
    lngReturnValue = CryptCreateHash(hCryptProv, CALG_MD5, 0, 0, hHash)
    If lngReturnValue = 0 Then Err.Raise Err.LastDllError, , "Could not create a Hash Object (CryptCreateHash API)"
    
    lngReturnValue = CryptHashData(hHash, HashData, Len(HashData), 0)
    If lngReturnValue = 0 Then Err.Raise Err.LastDllError, , "Could not calculate a Hash Value (CryptHashData API)"
    
    lngParams = GEN_KEY_BITS Or CRYPT_EXPORTABLE
    lngReturnValue = CryptDeriveKey(hCryptProv, CALG_RC4, hHash, lngParams, KeyName)
    If lngReturnValue = 0 Then Err.Raise Err.LastDllError, , "Could not create a session key (CryptDeriveKey API)"
    
    If hHash <> 0 Then CryptDestroyHash hHash
    
End Sub

Function RC4_Encrypt(ByVal Plaintext As String) As String

    'Encrypt with Client Write Key
    Dim lngLength As Long
    Dim lngReturnValue As Long
    
    lngLength = Len(Plaintext)
    lngReturnValue = CryptEncrypt(hClientWriteKey, 0, False, 0, Plaintext, lngLength, lngLength)

    RC4_Encrypt = Plaintext

End Function

Function RC4_Decrypt(ByVal Ciphertext As String) As String

    'Decrypt with Client Read Key
    Dim lngLength As Long
    Dim lngReturnValue As Long
    
    lngLength = Len(Ciphertext)
    lngReturnValue = CryptDecrypt(hClientReadKey, 0, False, 0, Ciphertext, lngLength)

    RC4_Decrypt = Ciphertext

End Function

Private Function GenerateRandomBytes(ByVal Length As Long, ByRef TheString As String) As Boolean

    'Generate Random Bytes
    Dim i As Integer

    Randomize
    TheString = ""
    For i = 1 To Length
        TheString = TheString & Chr(Int(Rnd * 256))
    Next
    
    GenerateRandomBytes = CryptGenRandom(hCryptProv, Length, TheString)

End Function

Private Function MD5_Hash(ByVal TheString As String) As String

    'Digest a String using MD5
    Dim lngReturnValue As Long
    Dim strHash As String
    Dim hHash As Long
    Dim lngHashLen As Long
    
    lngReturnValue = CryptCreateHash(hCryptProv, CALG_MD5, 0, 0, hHash)
    lngReturnValue = CryptHashData(hHash, TheString, Len(TheString), 0)
    lngReturnValue = CryptGetHashParam(hHash, HP_HASHVAL, vbNull, lngHashLen, 0)
    strHash = String(lngHashLen, vbNullChar)
    lngReturnValue = CryptGetHashParam(hHash, HP_HASHVAL, strHash, lngHashLen, 0)
    
    If hHash <> 0 Then CryptDestroyHash hHash
    
    MD5_Hash = strHash

End Function

