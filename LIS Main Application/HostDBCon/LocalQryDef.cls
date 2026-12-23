VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LocalQryDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum QSDefs
    m01_QS_Custom = 1
End Enum

Public Sub QuerySelect(tempDef As QSDefs, rstTemp As ADODB.Recordset, Optional mSetvalues As String = "")
Dim conTemp As New ADODB.Connection
Dim ExecValues As String
conTemp.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Data\Master_Svc.mdb;User Id=;Password=;"
conTemp.ConnectionTimeout = 30
conTemp.CursorLocation = adUseClient
conTemp.Open
Select Case tempDef
    Case 1: ExecValues = ""
End Select
ExecValues = ExecValues & mSetvalues
Set rstTemp = conTemp.Execute(ExecValues)
Set conTemp = Nothing
End Sub

