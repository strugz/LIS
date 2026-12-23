Attribute VB_Name = "modWebsocket"
Option Explicit

Public Const MagicString As String = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11"
Public Sha1 As New clsSHA1

Public Function HandleWebSockInput(myMessage As String) As String
Dim tempStr As String
tempStr = GetFieldValues(myMessage, "Sec-WebSocket-Key")
If Len(Trim(tempStr)) > 0 Then
    HandleWebSockInput = WebSockAck(tempStr)
Else
    HandleWebSockInput = GetBaseFrame(myMessage)
End If
End Function

Public Function GetFieldValues(mHeader As String, mFieldName As String) As String
Dim tempStr As String
Dim arrHeader() As String
Dim ctr As Integer
arrHeader = Split(mHeader, vbCrLf)
tempStr = ""
For ctr = 0 To UBound(arrHeader)
    If UCase(Left(arrHeader(ctr), Len(mFieldName))) = UCase(mFieldName) Then
        If InStr(1, arrHeader(ctr), ":") > 0 Then
            tempStr = Trim(Mid(arrHeader(ctr), InStr(1, arrHeader(ctr), mFieldName, vbTextCompare) + Len(mFieldName) + 1))
        End If
        Exit For
    End If
Next ctr
If InStr(1, tempStr, ",") > 0 Then
    GetFieldValues = Mid(tempStr, 1, InStr(1, tempStr, ",") - 1)
Else
    GetFieldValues = tempStr
End If
'Debug.Print GetFieldValues
End Function

Private Function WebSockAck(mWSkey As String) As String
Dim tempStr As String
Dim tempReplyKey As String
tempReplyKey = Sha1.Sha1(mWSkey & MagicString)
tempStr = "HTTP/1.1 101 Switching Protocols" & vbCrLf & _
    "Upgrade: WebSocket" & vbCrLf & _
    "Connection: Upgrade" & vbCrLf & _
    "Sec-WebSocket-Accept: " & Sha1.HexToBase64(tempReplyKey) & vbCrLf & vbCrLf
WebSockAck = tempStr
End Function

Public Function GetBaseFrame(msg As String) As String
Dim mMask As Boolean
Dim PayLoadLen As Integer
Dim PayLoadLenEx As Integer
Dim mBinary As String
Dim MaskKey As String
Dim NewMaskKey As String
Dim opCode As String
Dim LastFragment As Boolean
Dim mPayloadData As String
Dim ctr As Integer
Dim MaskCount As Integer
Dim mStart As Integer
Dim tempStr As String
'Debug.Print InStr(1, msg, vbLf) & " / " & Len(msg)
tempStr = ""
NewMaskKey = ""
mMask = False
LastFragment = False
mBinary = Str2Bin(msg)
'Debug.Print mBinary
If Len(mBinary) > 0 Then
    If Mid(mBinary, 1, 1) = "1" Then
        LastFragment = True
    End If
'    Debug.Print "LAST FRAGMENT: " & LastFragment
    If Mid(mBinary, 9, 1) = "1" Then
        mMask = True
    End If
    opCode = Hex$(bin2dec(Mid(mBinary, 5, 4)))
    PayLoadLen = bin2dec(Mid(mBinary, 10, 7))
    If PayLoadLen = 126 Then
        PayLoadLenEx = bin2dec(Mid(mBinary, 17, 16))
        If mMask Then
            MaskKey = Mid(mBinary, 33, 32)
            mPayloadData = Mid(mBinary, 65)
        Else
            MaskKey = ""
            mPayloadData = Mid(mBinary, 33)
        End If
        PayLoadLen = PayLoadLenEx
    Else
        If mMask Then
            MaskKey = Mid(mBinary, 17, 32)
            mPayloadData = Mid(mBinary, 49)
        Else
            MaskKey = ""
            mPayloadData = Mid(mBinary, 17)
        End If
    End If
    MaskCount = Int(PayLoadLen / 4)
    ctr = 1
    For ctr = 1 To MaskCount
        NewMaskKey = NewMaskKey & MaskKey
    Next ctr
    MaskCount = Int(PayLoadLen Mod 4) * 8
    If MaskCount > 0 Then
        NewMaskKey = NewMaskKey & Mid(MaskKey, 1, MaskCount)
    End If
    mStart = 1
    For ctr = 1 To PayLoadLen
        If ctr = 1 Then
            tempStr = Chr(bin2dec(Mid(mPayloadData, mStart, 8)) Xor bin2dec(Mid(NewMaskKey, mStart, 8)))
        Else
            tempStr = tempStr & Chr(bin2dec(Mid(mPayloadData, mStart, 8)) Xor bin2dec(Mid(NewMaskKey, mStart, 8)))
        End If
        mStart = mStart + 8
    Next ctr
End If
If opCode = "A" Then
    tempStr = "<PONG>"
ElseIf opCode = "9" Then
    tempStr = "<PING>"
ElseIf opCode = "8" Then
    tempStr = "<CLOSECONNECTION>"
End If
GetBaseFrame = tempStr
End Function

Public Function SetBaseFrame(msg As String, mMasked As Boolean, Optional opCode As String = "TEXT") As String
Dim tempStr As String
Dim mBinary As String
Dim mOpcodeText As String
Dim mMaskCode As String
Dim PayLoadLen As String
Dim PayLoadLenEx As String
Dim MaskKey As String
Dim ctr As Integer
Dim mPayloadData As String
Dim mStart As Integer
Dim msgBinary As String
Dim maskStart As Integer
tempStr = ""
msgBinary = Str2Bin(msg)
Select Case opCode
    Case "TEXT"
        mOpcodeText = "0001"
    Case "PING"
        mOpcodeText = "1001"
        msg = "HELLO"
End Select
If mMasked Then
    mMaskCode = "1"
Else
    mMaskCode = "0"
End If
If Len(msg) >= 126 Then
    PayLoadLen = "1111110"
    PayLoadLenEx = String(16 - Len(dec2bin(Len(msg))), "0") & dec2bin(Len(msg))
    PayLoadLen = PayLoadLen & PayLoadLenEx
Else
    PayLoadLen = Right(dec2bin(Len(msg)), 7)
End If

If mMaskCode = "1" Then
    MaskKey = GenerateMask
Else
    MaskKey = ""
End If
mBinary = "1000" & mOpcodeText & mMaskCode & PayLoadLen & MaskKey
mStart = 1
mPayloadData = ""
For ctr = 1 To Len(msg)
    If mMasked Then
        Select Case (ctr Mod 4)
            Case 1: maskStart = 1
            Case 2: maskStart = 9
            Case 3: maskStart = 17
            Case 0: maskStart = 25
        End Select
        If ctr = 1 Then
            mPayloadData = Chr(bin2dec(Mid(msgBinary, mStart, 8)) Xor bin2dec(Mid(MaskKey, maskStart, 8)))
        Else
            mPayloadData = mPayloadData & Chr(bin2dec(Mid(msgBinary, mStart, 8)) Xor bin2dec(Mid(MaskKey, maskStart, 8)))
        End If
    Else
        If ctr = 1 Then
            mPayloadData = Chr(bin2dec(Mid(msgBinary, mStart, 8)))
        Else
            mPayloadData = mPayloadData & Chr(bin2dec(Mid(msgBinary, mStart, 8)))
        End If
    End If
    mStart = mStart + 8
Next ctr
mStart = 1
For ctr = 1 To Int(Len(mBinary) / 8)
    If ctr = 1 Then
        tempStr = Chr(bin2dec(Mid(mBinary, mStart, 8)))
    Else
        tempStr = tempStr & Chr(bin2dec(Mid(mBinary, mStart, 8)))
    End If
    mStart = mStart + 8
Next ctr
tempStr = tempStr & mPayloadData
SetBaseFrame = tempStr
End Function

Private Function GenerateMask() As String
Dim tempStr As String
Dim ctr As Integer
Do While Len(tempStr) <> 32
    tempStr = ""
    For ctr = 1 To 4
        tempStr = tempStr & dec2bin(Int((Rnd * 1) * 255))
    Next ctr
Loop
GenerateMask = tempStr
End Function
