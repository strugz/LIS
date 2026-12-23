VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MessageDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Dim ConvertedMess As String
Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim StrDate As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp As Variant
Dim tmpResult() As String

On Error GoTo errFound
    
ConvertedMess = ConvertMess(mess)

    ctr2 = 0
    
    If InStr(1, ConvertedMess, "ADT=") > 0 Then
        StrDate = Mid(ConvertedMess, InStr(1, ConvertedMess, "ADT=") + 5, 19) '& " " & Mid(ConvertedMess, InStr(1, ConvertedMess, "ADT=") + 8, 8)
        If Not IsDate(StrDate) Then StrDate = CStr(Now)
    Else
        StrDate = CStr(Now)
    End If
    StrDate = Format(StrDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCrLf
    strTemp = ""
    arrTemp = Split(Exams, ",")
    For ctr = 0 To UBound(arrTemp) - 1
        If InStr(1, ConvertedMess, arrTemp(ctr)) > 0 Then
            ctr2 = ctr2 + 1
            
                      
                If Val(GetSetting("Lab-I", "Host_IQ200", "NoneValueSet", "0")) = "1" Then
                        If Val(GetSetting("Lab-I", "Host_IQ200", "ResultValueSet", "0")) = "1" Then 'Conventional
                        
                            tmpResult = Split(getStrResult(1, ConvertedMess, arrTemp(ctr)), " ")
                            
                            If UBound(tmpResult) = 1 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & tmpResult(1) & strEndString
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                           
                        Else                                                                        'SI
                            tmpResult = Split(getStrResult(2, ConvertedMess, arrTemp(ctr)), " ")
                            If UBound(tmpResult) = 1 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & tmpResult(1) & strEndString
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                        End If
                Else
                    If getStrResult(1, ConvertedMess, arrTemp(ctr)) <> "NONE" Then
                        If Val(GetSetting("Lab-I", "Host_IQ200", "ResultValueSet", "0")) = "1" Then 'Conventional
                            tmpResult = Split(getStrResult(1, ConvertedMess, arrTemp(ctr)), " ")
                            If UBound(tmpResult) = 1 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & tmpResult(1) & strEndString
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                        Else                                                                        'SI
                            tmpResult = Split(getStrResult(2, ConvertedMess, arrTemp(ctr)), " ")
                            If UBound(tmpResult) = 1 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & tmpResult(1) & strEndString
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & tmpResult(0) & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                        End If
                    End If
                End If
                 
           
            
            
'            If Val(GetSetting("Lab-I", "Host_IQ200", "NoneValueSet", "0")) = "1" Then
'                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & getStrResult(1, ConvertedMess, arrTemp(ctr)) & "|" & "" & "||" & getStrResult(2, ConvertedMess, arrTemp(ctr)) & strEndString
'            Else
'                If getStrResult(1, ConvertedMess, arrTemp(ctr)) <> "NONE" Then
'                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & getStrResult(1, ConvertedMess, arrTemp(ctr)) & "|" & "" & "||" & getStrResult(2, ConvertedMess, arrTemp(ctr)) & strEndString
'                End If
'            End If
            
        End If
    Next ctr
    If Len(Trim(strTemp)) > 0 Then segment_OBX = strTemp Else segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
Dim strTemp As String

ConvertedMess = ConvertMess(mess)

On Error GoTo errFound
strTemp = ""
strTemp = "ORI|" & InstrumentID & "|" 'Instrument ID
strTemp = strTemp & getStrResult(3, ConvertedMess, "ID=") & "|" 'Name / Patient ID
strTemp = strTemp & getStrResult(4, ConvertedMess, "SID=") & "|" 'Sample ID Number
strTemp = strTemp & "" & "|" 'Rack Number
strTemp = strTemp & "" & "|" 'Tube Position
strTemp = strTemp & "" & "|" 'Sequence Number
strTemp = strTemp & "" & "|" 'Patient ID
strTemp = strTemp & "" & "|" 'Birthdate
strTemp = strTemp & "" & "|" 'Room
strTemp = strTemp & "" & "|" 'Age
strTemp = strTemp & "" & "|" 'Sex
strTemp = strTemp & "" & "|" 'Specimen
strTemp = strTemp & "" & "|" 'Reserve 6 - definitive
strTemp = strTemp & "" & "|" 'Doctor
strTemp = strTemp & "" & "|" 'Civil Status
strTemp = strTemp & "" & "|" 'Reserve 9
strTemp = strTemp & "|" 'Reserve 10
strTemp = strTemp & "" 'Reserve 11
segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo As Variant
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX() As String
Dim arrOBI() As String
Dim tempstr As String
If segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempstr = ""
    arrOBX = Split(segment_OBX(message), "<SP>")
    arrOBI = Split(segment_OBI(message), vbCrLf)
    ctrOBX = UBound(arrOBX)
    ctrOBI = UBound(arrOBI)
    If ctrOBX = ctrOBI Then
        If ctrOBX > 0 Then
            For ctr = 0 To ctrOBX
                msgHL7format = arrOBX(ctr)
                OtherInfo = Split(arrOBI(ctr), "|")
                tempstr = tempstr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next ctr
        Else
            msgHL7format = segment_OBX(message)
            OtherInfo = Split(segment_OBI(message), "|")
            tempstr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempstr
End If
End Function

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
End Property

Public Property Get InstrumentID() As String
    InstrumentID = mInstrumentID
End Property

Public Property Get Version() As String
    Version = App.Major & "." & App.Minor & "." & App.Revision
End Property

Public Property Get Comments() As String
    Comments = App.Comments
End Property

Public Property Get CompanyName() As String
    CompanyName = App.CompanyName
End Property

Public Property Get MessageFormat() As String
    MessageFormat = mMessageFormat
End Property

Public Property Get QueryMode() As Boolean
    QueryMode = mQueryMode
End Property

Public Function ConvertMess(mess As String) As String
Dim strTemp As String
Dim i As Integer, i2 As Integer
Dim aMess() As String, bMess As String
i = 1
mess = mess '& "    "
    'aMess = Split(mess, "")
    aMess = Split(mess, Chr(2))
    For i = 1 To UBound(aMess)
        If InStr(1, aMess(i), Chr(23)) Then 'InStr(1, aMess(i), "")
            strTemp = strTemp & Mid$(Left(aMess(i), Len(aMess(i)) - 4), 2, Len(Left(aMess(i), Len(aMess(i)) - 4)))
        Else
            strTemp = strTemp & Mid$(Left(aMess(i), Len(aMess(i)) - 4), 2, Len(Left(aMess(i), Len(aMess(i)) - 4)))
            strTemp = Replace(strTemp, Chr(3), "")
        End If
    
    Next
    
    i2 = 1
    Do While i2 < Len(strTemp)
        If Mid$(strTemp, i2, 2) <> "00" Then
            bMess = bMess & Chr$(Val("&H" & Mid$(strTemp, i2, 2)))
        End If
    i2 = i2 + 2
    
    Loop
ConvertMess = bMess
End Function

Public Function InvertMess(mess As String) As String
Dim x As Integer, y As Integer, fn As Integer
Dim iMess As String, fMess As String
x = 1

Do While x <= Len(Trim(mess))
    If Mid$(mess, x, 1) = Chr(13) Then
        iMess = iMess & "0" & Hex$(13) & "00"
    ElseIf Mid$(mess, x, 1) = Chr(10) Then
        iMess = iMess & "0" & Hex$(10) & "00"
    Else
        iMess = iMess & Hex$(Asc(Mid$(mess, x, 1))) & "00"
    End If

x = x + 1

Loop

y = 1
fn = 1

If Len(iMess) > 239 Then
    Do While y < Len(iMess)
        fMess = fMess & Chr(2) & fn & Mid$(iMess, y, 239) & Chr(23) & ASTMChecksum(y & Mid$(iMess, y, 239)) & vbCrLf
    y = y + 239
    fn = fn + 1
    Loop

Else
    fMess = Chr(2) & y & iMess & Chr(23) & ASTMChecksum(y & iMess) & vbCrLf
End If

InvertMess = fMess

End Function

Private Sub Class_Initialize()
    mInstrumentID = GetSetting("Lab-I", "Host_IQ200", "InstrumentID", "IQ200")
End Sub

Public Sub showSettings()
    frmSettings.Show 1
End Sub

'---------------------------------------------------------------Add-----------------------------------------------------------------------------


Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempstr As String
Dim tempstr2 As String
Dim ctr As Integer

Dim msgArr() As String
Dim myArr() As String



If Len(Trim(myMessage)) > 0 Then
        msgArr = Split(myMessage, vbCrLf)
        
       
        For ctr = 0 To UBound(msgArr)
            If Len(msgArr(ctr)) > 0 Then
                myArr = Split(msgArr(ctr), "|")
                    tempstr = "<?xml version=" & Chr(34) & "1.0" & Chr(34) & "?>" & vbCrLf
                    tempstr = tempstr & "<SI BF=" & Chr(34) & "URN" & Chr(34) & " WO=" & Chr(34) & "run" & Chr(34) & ">" & myArr(1) & "<" & "DEMOG LName=" & Chr(34) & myArr(26) & Chr(34)
                    tempstr = tempstr & " FName=" & Chr(34) & myArr(27) & Chr(34) & " MName=" & Chr(34) & myArr(28) & Chr(34) & " Loc=" & Chr(34) & Chr(34) & " RecNum=" & Chr(34) & Chr(34) & " Gender=" & Chr(34)
                    tempstr = tempstr & Left$(myArr(24), 1) & Chr(34) & " DOB=" & Chr(34) & myArr(25) & Chr(34) & "/></SI>"
                    
            End If
                
   
        Next
    
End If
ProcessRequest = InvertMess(tempstr)
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArryQ() As String
Dim ctr As Integer
Dim mString As String
tempAllMessage = Mid(AllMessage, InStr(1, AllMessage, Chr(2)))
tempAllMessage = ConvertMess(tempAllMessage)

tempAllMessage = Replace(tempAllMessage, Chr(5), "") 'ENQ
tempAllMessage = Replace(tempAllMessage, Chr(2), "") 'STX
tempAllMessage = Replace(tempAllMessage, Chr(3), "") 'ETX
tempAllMessage = Replace(tempAllMessage, Chr(23), "") 'ETB
tempAllMessage = Replace(tempAllMessage, Chr(4), "") 'EOT

myArr = Split(tempAllMessage, vbLf)
If UBound(myArr) = 0 Then
    tempAllMessage = Mid(tempAllMessage, InStr(1, tempAllMessage, ">") + 1)
    tempAllMessage = Mid(tempAllMessage, 1, InStr(1, tempAllMessage, "<") - 1)
    rtrnSampleID = tempAllMessage
Else
    For ctr = 0 To UBound(myArr) - 1
        If InStr(1, myArr(ctr), "<SIQ>") = 1 Then
            ArryQ = Split(myArr(ctr), "|")
            If Len(rtrnSampleID) > 0 Then
                rtrnSampleID = rtrnSampleID & "|" & Mid$(myArr(ctr), 5, 11)
            Else
                rtrnSampleID = Mid$(myArr(ctr), 6, 11)
            End If
        End If
    Next
End If
ProcessHostQuery = rtrnSampleID
    
End Function

Private Function ASTMChecksum(myStr As String) As String
Dim CheckSum As Long
Dim lenCtr As Integer
CheckSum = 0
lenCtr = 1
Do While lenCtr <= Len(myStr)
    CheckSum = CheckSum + Asc(Mid(myStr, lenCtr, 1)) And 255
    lenCtr = lenCtr + 1
Loop
ASTMChecksum = Right(Hex$(Val(CheckSum) + 16), 2)
End Function

Public Function Flags(mTrans As String, mMsg As String) As String
Dim mString As String
mString = Mid(mMsg, InStr(1, mMsg, Chr(2)))
mString = Left$(ConvertMess(mString), 5)

Select Case mString
    Case "<IRIS": Flags = "P"
    Case "<SIQ>": Flags = "Q"
    Case "<?xml": Flags = "R"
End Select
'Debug.Print "<" & mMsg & ">"
End Function


