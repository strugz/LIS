Attribute VB_Name = "modWebParser"
Option Explicit

Private Function LoadBinary(ByVal strFileName As String) As String
Dim ff As Integer
    ff = FreeFile
    Open strFileName For Binary As #ff
        LoadBinary = Input(FileLen(strFileName), #ff)
    Close #ff
End Function

Public Function ParseLMSCommand(mTemplate As String) As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim fieldIndex As String
Select Case Format(mTemplate, ">")
    Case "INDEX.LMS"
        Set rstTemp = myConnection.Execute("Select * from tbHospitalInfo where active=1")
        tempStr = LoadBinary(GetSetting("iResultMon", "WebServices", "HomeDir", app.Path) & "\index.html")
        With rstTemp
            If .RecordCount = 1 Then
                For ctr = 0 To .Fields.Count - 1
                    If .Fields(ctr).Type = 200 Then
                        fieldIndex = "<?fld" & String(2 - Len(CStr(Trim(ctr))), "0") & CStr(Trim(ctr)) & ">"
                        tempStr = Replace(tempStr, fieldIndex, .Fields(ctr).Value & "")
                    End If
                Next ctr
            End If
        End With
End Select
ParseLMSCommand = tempStr
Set rstTemp = Nothing
End Function
