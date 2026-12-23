Attribute VB_Name = "MyConect"
Option Explicit

Public con As New ADODB.Connection
Public rs As New ADODB.Recordset
Public rs2, rs3 As New ADODB.Recordset
Public myConString As String

Public Sub StrConect()
On Error GoTo ErrorHandler
con.Open myConString
Exit Sub
ErrorHandler:

End Sub





