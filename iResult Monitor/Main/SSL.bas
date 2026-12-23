Attribute VB_Name = "SSLv3_zr0ized"
'Encryption Object
Public SecureSession(200) As clsCrypt
'Variables for Parsing
Public Layer(200) As Integer
Public SeekLen(200) As Integer

'Encryption Keys
Public MASTER_KEY(200) As String
Public CLIENT_READ_KEY(200) As String
Public CLIENT_WRITE_KEY(200) As String

'Server Attributes
Public PUBLIC_KEY(200) As String
Public ENCODED_CERT(200) As String
Public CONNECTION_ID(200) As String

'Counters
Public SEND_SEQUENCE_NUMBER(200) As Double
Public RECV_SEQUENCE_NUMBER(200) As Double

'Hand Shake Variables
Public CLIENT_HELLO(200) As String
Public CHALLENGE_DATA(200) As String


Private Sub CertToPublicKey(Index As Integer)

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

    ASNStart = InStr(1, ENCODED_CERT(Index), Chr(48) & Chr(129) & Chr(137) & Chr(2) & Chr(129) & Chr(129) & Chr(0)) + lStart
    ASNKEY = Mid(ENCODED_CERT(Index), ASNStart, 128)

    sRevKey = ReverseString(ASNKEY)

    sBlkLen = CStr(Hex(lPbkLen \ 256))
    If Len(sBlkLen) = 1 Then sBlkLen = "0" & sBlkLen

    PUBLIC_KEY(Index) = (HexToBin( _
            "06020000" & _
            "00A40000" & _
            "52534131" & _
            "00" & sBlkLen & "0000" & _
            "01000100") & sRevKey)

End Sub

Public Function VerifyMAC(ByVal DecryptedRecord As String, Index As Integer) As Boolean

    'Verify the Message Authentication Code
    Dim PrependedMAC As String
    Dim RecordData As String
    Dim CalculatedMAC As String
    
    PrependedMAC = Mid(DecryptedRecord, 1, 16)
    RecordData = Mid(DecryptedRecord, 17)
    
    CalculatedMAC = SecureSession(Index).MD5_Hash(CLIENT_READ_KEY(Index) & RecordData & RecvSequence(Index))
    
    Call IncrementRecv(Index)

    If CalculatedMAC = PrependedMAC Then
        VerifyMAC = True
    Else
        VerifyMAC = False
    End If

End Function

Private Function SendSequence(Index As Integer) As String

    'Convert Send Counter to a String
    Dim TempString As String
    Dim TempSequence As Double
    Dim TempByte As Double
    
    TempSequence = SEND_SEQUENCE_NUMBER(Index)
    
    For i = 1 To 4
        TempByte = 256 * ((TempSequence / 256) - Int(TempSequence / 256))
        TempSequence = Int(TempSequence / 256)
        TempString = Chr(TempByte) & TempString
    Next
    
    SendSequence = TempString

End Function

Private Function RecvSequence(Index As Integer) As String

    'Convert Receive Counter to a String
    Dim TempString As String
    Dim TempSequence As Double
    Dim TempByte As Double
    
    TempSequence = RECV_SEQUENCE_NUMBER(Index)
    
    For i = 1 To 4
        TempByte = 256 * ((TempSequence / 256) - Int(TempSequence / 256))
        TempSequence = Int(TempSequence / 256)
        TempString = Chr(TempByte) & TempString
    Next
    
    RecvSequence = TempString

End Function

'Public Sub SendClientHello(ByRef socket As Winsock, Index As Integer)
'
'    'Send Client Hello
'    Layer(Index) = 0
'    ''debug.print "sent client hello msg, layer at step1, 0" & vbCrLf
'    Call SecureSession(Index).GenerateRandomBytes(16, CHALLENGE_DATA(Index))
'
'    SEND_SEQUENCE_NUMBER(Index) = 0
'    RECV_SEQUENCE_NUMBER(Index) = 0
'
'    CLIENT_HELLO(Index) = Chr(1) & _
'                    Chr(0) & Chr(2) & _
'                    Chr(0) & Chr(3) & _
'                    Chr(0) & Chr(0) & _
'                    Chr(0) & Chr(Len(CHALLENGE_DATA(Index))) & _
'                    Chr(1) & Chr(0) & Chr(128) & _
'                    CHALLENGE_DATA(Index)
'
'    'If socket.State = 7 Then socket.SendData AddRecordHeader(CLIENT_HELLO(Index), Index)
'socket.SendData AddRecordHeader(CLIENT_HELLO(Index), Index)
'End Sub

'Public Sub SendMasterKey(ByRef socket As Winsock, Index As Integer)
'
'    Layer(Index) = 1
'    Call SecureSession(Index).GenerateRandomBytes(32, MASTER_KEY(Index))
'
'    Call CertToPublicKey(Index)
'
'    socket.SendData AddRecordHeader(Chr(2) & _
'                                    Chr(1) & Chr(0) & Chr(128) & _
'                                    Chr(0) & Chr(0) & _
'                                    Chr(0) & Chr(128) & _
'                                    Chr(0) & Chr(0) & _
'                                    SecureSession(Index).ExportKeyBlob(MASTER_KEY(Index), CLIENT_READ_KEY(Index), CLIENT_WRITE_KEY(Index), CHALLENGE_DATA(Index), CONNECTION_ID(Index), PUBLIC_KEY(Index)), Index)
'
'End Sub
'
'Public Sub SendClientFinish(ByRef socket As Winsock, Index As Integer)
'
'    'Send ClientFinished Message
'    Layer(Index) = 2
'    'debug.print "in sendclientfinish area, step 3, layer2" & vbCrLf
'    Call SSLSend(socket, Chr(3) & CONNECTION_ID(Index), Index)
'
'End Sub
'
'Public Sub SSLSend(ByRef socket As Winsock, ByVal Plaintext As String, Index As Integer)
'
'    'Send Plaintext as an Encrypted SSL Record
'    Dim SSLRecord As String
'    Dim OtherPart As String
'    Dim SendAnother As Boolean
'
'    If Len(Plaintext) > 32751 Then
'        SendAnother = True
'        Plaintext = Mid(Plaintext, 1, 32751)
'        OtherPart = Mid(Plaintext, 32752)
'    Else
'        SendAnother = False
'    End If
'
'    SSLRecord = AddMACData(Plaintext, Index)
'    SSLRecord = SecureSession(Index).RC4_Encrypt(SSLRecord)
'    SSLRecord = AddRecordHeader(SSLRecord, Index)
'
'    socket.SendData SSLRecord
'    'debug.print SSLRecord & vbCrLf
'
'    If SendAnother = True Then
'        Call SSLSend(socket, OtherPart, Index)
'        'debug.print OtherPart & vbCrLf
'    End If
'
'End Sub
'
'Private Function AddMACData(ByVal Plaintext As String, Index As Integer) As String
'
'    'Prepend MAC Data to the Plaintext
'    AddMACData = SecureSession(Index).MD5_Hash(CLIENT_WRITE_KEY(Index) & Plaintext & SendSequence(Index)) & Plaintext
'
'End Function
'
'Private Function AddRecordHeader(ByVal RecordData As String, Index As Integer) As String
'
'    'Prepend SLL Record Header to the Data Record
'    Dim FirstChar As String
'    Dim LastChar As String
'    Dim TheLen As Long
'
'    TheLen = Len(RecordData)
'
'    FirstChar = Chr(128 + (TheLen \ 256))
'    LastChar = Chr(TheLen Mod 256)
'
'    AddRecordHeader = FirstChar & LastChar & RecordData
'
'    Call IncrementSend(Index)
'
'End Function
'
'Public Sub IncrementSend(Index As Integer)
'
'    'Increment Counter for Each Record Sent
'    SEND_SEQUENCE_NUMBER(Index) = SEND_SEQUENCE_NUMBER(Index) + 1
'    If SEND_SEQUENCE_NUMBER(Index) = 4294967296# Then SEND_SEQUENCE_NUMBER(Index) = 0
'
'End Sub
'
'Public Sub IncrementRecv(Index)
'
'    'Increment Counter for Each Record Received
'    RECV_SEQUENCE_NUMBER(Index) = RECV_SEQUENCE_NUMBER(Index) + 1
'    If RECV_SEQUENCE_NUMBER(Index) = 4294967296# Then RECV_SEQUENCE_NUMBER(Index) = 0
'
'End Sub
'
'Public Function BytesToLen(ByVal TwoBytes As String) As Long
'
'    'Convert Byte Pair to Packet Length
'    Dim FirstByteVal As Long
'    FirstByteVal = Asc(Left(TwoBytes, 1))
'    If FirstByteVal >= 128 Then FirstByteVal = FirstByteVal - 128
'
'    BytesToLen = 256 * FirstByteVal + Asc(Right(TwoBytes, 1))
'
'End Function
'
'Private Function HexToBin(ByVal HexString As String) As String
'
'    'Convert a Hexadecimal String to characters
'    Dim BinString As String
'    For i = 1 To Len(HexString) Step 2
'        BinString = BinString & Chr(Val("&H" & Mid(HexString, i, 2)))
'    Next i
'    HexToBin = BinString
'
'End Function
'
'Public Function ReverseString(ByVal TheString As String) As String
'
'    'Reverse String
'    Dim Reversed As String
'    For i = Len(TheString) To 1 Step -1
'        Reversed = Reversed & Mid(TheString, i, 1)
'    Next i
'    ReverseString = Reversed
'
'End Function
'
'Public Sub ProcessData(ByVal TheData As String)
'
'    'Do Something with the Decrypted Data
'    'txtBox.SelStart = Len(txtBox.text)
'    'txtBox.SelText = TheData
'
'End Sub
