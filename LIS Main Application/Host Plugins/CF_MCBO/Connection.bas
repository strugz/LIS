Attribute VB_Name = "MyConect"
Option Explicit

Public con As New ADODB.connection
Public rs As New ADODB.Recordset

Sub StrConect()
con.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & App.Path & "\ORGANISM.mdb"
con.Open
End Sub

