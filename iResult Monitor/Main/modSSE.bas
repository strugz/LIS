Attribute VB_Name = "modSSE"
Option Explicit

Public Function SetSSE(msg As String) As String
Dim tempStr As String
tempStr = "Content-Type: text/event-stream"
tempStr = tempStr & vbCrLf & "Cache-Control: no-cache"
tempStr = tempStr & vbCrLf & "data: " & msg
SetSSE = tempStr
End Function
