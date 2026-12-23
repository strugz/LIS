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

Public Function segment_OBX(mess As Variant) As String
Dim strTemp As String
Dim arrStr() As String
Dim arrResult() As String
Dim ctr, ctr2, order As Integer
Dim resultDate As String
Dim mStatus As String
Dim strEndString As String
Dim strControl As String
strControl = ""
order = 1
mStatus = "START"
strEndString = ""
arrStr = Split(mess, vbCrLf)
For ctr = 0 To UBound(arrStr) - 1
    If Len(arrStr(ctr)) = 2 Then
    ElseIf Mid(arrStr(ctr), 1, 1) = ":" Then
        If Right(arrStr(ctr), 2) = "34" Then
            mStatus = "GETDATE"
        ElseIf Right(arrStr(ctr), 2) = "1C" Then
            mStatus = "GETRESULT"
        Else
        End If
    Else
        If mStatus = "GETDATE" Then
            resultDate = Format(getDate(Mid(arrStr(ctr), 7, 20)), "YYYYMMddHHmmss")
            strEndString = "|||||||||" & resultDate & "|" & InstrumentID
        ElseIf mStatus = "GETRESULT" Then
            Select Case Val(Right(arrStr(ctr), 2))
                Case 21
                Case 60
                    strControl = arrStr(ctr)
                    arrResult = Split(getResults2(arrStr(ctr)), "|")
                    For ctr2 = 0 To UBound(arrResult)
                        strTemp = strTemp & "OBX|" & Trim(Str(order)) & "|ST|" & Replace(arrResult(ctr2), " ", "||") & strEndString & vbCrLf
                        order = order + 1
                    Next ctr2
                Case 50
                Case 1 To 13
                    If Val(Right(arrStr(ctr), 2)) > 1 Then
                        arrResult = Split(getResults2(strControl), "|")
                        For ctr2 = 0 To UBound(arrResult)
                            strTemp = strTemp & "OBX|" & Trim(Str(order)) & "|ST|" & Replace(arrResult(ctr2), " ", "||") & strEndString & vbCrLf
                            order = order + 1
                        Next ctr2
                    End If
                    arrResult = Split(getResults(arrStr(ctr)), "|")
                    For ctr2 = 0 To UBound(arrResult)
                        strTemp = strTemp & "OBX|" & Trim(Str(order)) & "|ST|" & Replace(arrResult(ctr2), " ", "||") & strEndString & vbCrLf
                        order = order + 1
                    Next ctr2
                    strTemp = strTemp & "<SP>"
                Case Else
            End Select
        End If
    End If
Next ctr
On Error GoTo errFound
    If Len(Trim(strTemp)) = 0 Then
        segment_OBX = "ERRCONV"
    Else
        segment_OBX = strTemp
    End If
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim strTemp As String
Dim arrStr() As String
Dim arrResult() As String
Dim arrInsert() As String
Dim ctr, ctr2, order As Integer
Dim resultDate As String
Dim mStatus As String
Dim strEndString As String
Dim insertString As String
order = 1
mStatus = "START"
strEndString = "|||||||00000000000000000000000000000000000000|||0000||0000"
arrStr = Split(mess, vbCrLf)
For ctr = 0 To UBound(arrStr) - 1
    If Len(arrStr(ctr)) = 2 Then
    ElseIf Mid(arrStr(ctr), 1, 1) = ":" Then
        If Right(arrStr(ctr), 2) = "1C" Then
            mStatus = "GETRESULT"
        Else
            mStatus = ""
        End If
    Else
        If mStatus = "GETRESULT" Then
            Select Case Val(Right(arrStr(ctr), 2))
                Case 21
                    arrInsert = Split(insertString, "|")
                    For ctr2 = 0 To UBound(arrInsert) - 1
                        If Len(Trim(arrInsert(ctr2))) > 0 Then
                            strTemp = strTemp & "ORI|" & InstrumentID & "|" & arrInsert(ctr2) & "||||" & Trim(Left(arrStr(ctr), 12)) & strEndString & vbCrLf
                        End If
                    Next ctr2
                    insertString = ""
                Case 1 To 13
                    insertString = insertString & Right(arrStr(ctr), 2) & "|"
            End Select
        End If
    End If
Next ctr
If Len(Trim(strTemp)) = 0 Then
    segment_OBI = "ERRCONV"
Else
    segment_OBI = strTemp
End If
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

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

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
End Property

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

Private Function getDate(mess As String) As String
    getDate = Mid(mess, 1, 2) & "-" & Mid(mess, 5, 3) & "-" & Mid(mess, 10, 2) & " " & Mid(mess, 15, 2) & ":" & Mid(mess, 19, 2)
End Function

Private Function getResults(mess As String) As String
Dim tempArr() As String
Dim ctr As Integer
Dim strTemp, tempMess As String
tempMess = Trim(Left(mess, Len(mess) - 2))
strTemp = ""
If InStr(1, mess, "*") > 0 Or Len(tempMess) <> 8 Then
    If InStr(mess, "*") > 0 Then
        tempArr = Split(mess, "*")
        strTemp = "PT " & tempArr(0) & "|"
        strTemp = strTemp & "PTACT " & tempArr(1) & "|"
        strTemp = strTemp & "PTINR " & Mid(tempArr(2), 1, InStr(1, tempArr(2), " ") - 1) & "|"
        strTemp = strTemp & "FIB " & Mid(tempArr(2), InStr(1, tempArr(2), " ") + 1, InStr(InStr(1, tempArr(2), " ") + 1, tempArr(2), " ") - (InStr(1, tempArr(2), " ") + 1))
    Else
        If Len(Trim(tempMess)) > 4 Then
            strTemp = "PT " & Trim(Mid(tempMess, 1, 4)) & "|"
            strTemp = strTemp & "PTACT " & Trim(Mid(tempMess, 6, 4)) & "|"
            strTemp = strTemp & "PTINR " & Trim(Mid(tempMess, 10, 4)) & "|"
            strTemp = strTemp & "FIB " & Trim(Mid(tempMess, 14, 4))
        Else
            strTemp = "PT " & tempMess
        End If
    End If
        getResults = strTemp
Else
    getResults = "APTT " & Mid(mess, 1, 4) & "|" & "APTTR " & Mid(mess, 5, 4)
End If
End Function

Private Function getResults2(mess As String) As String
Dim myMess As String
Dim arrTemp() As String
Dim ctr As Integer
Dim strTemp As String
myMess = Trim(mess)
arrTemp = Split(myMess, "  ")
Select Case UBound(arrTemp)
    Case 6
        strTemp = "PTNP " & arrTemp(0) & "|"
        strTemp = strTemp & "FIBNP " & arrTemp(1)
    Case 4
        strTemp = "PTNP " & arrTemp(0) & "|"
        strTemp = strTemp & "FIBNP " & arrTemp(1) & "|"
        strTemp = strTemp & "APTTNP " & Trim(Left(arrTemp(2), 4))
    Case 9
        strTemp = "APTTNP " & arrTemp(0)
End Select
getResults2 = Replace(strTemp, "*", "")
End Function

