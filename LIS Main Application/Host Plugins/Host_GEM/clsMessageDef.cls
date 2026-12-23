VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMessageDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Function segment_OBX(mess As Variant) As String
Dim strtemp As String
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrTemp3 As Variant
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim ExamName As String
ctr2 = 0
strtemp = ""
arrTemp = Split(mess, vbLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|ILAB300" & vbCr
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrTemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrTemp3(3), ">")
            End If
            strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & arrTemp2(3) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
        End If
    Next ctr
    segment_OBX = strtemp
End Function


