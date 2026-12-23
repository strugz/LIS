VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Barcode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Dim rstBarcode As New ADODB.Recordset

'Public Sub PrintBarcode(pID As String, pName As String, pSID As String, pSection As String, pSeq As String, pDate As String, pCopies As String, Optional pSpecimen As String = "", Optional pSID2 As String = "", Optional pSIDTrans As Integer = 1, Optional pHospID As String = "")
'DataToPrint, strSection, intNumCopies
Public Sub PrintBarcode(pData As String, Optional pSection As String, Optional pCopies As String = "1")
Dim tempStr As String
Dim arrTemp() As String
Dim ctr As Integer
Dim CopyOverride As String
On Error Resume Next
CopyOverride = pCopies
If Val(GetSetting("LMS", "Barcode", "ShowPrintCopy", "0")) = 1 Then
    CopyOverride = ShowPrintCopy(pCopies)
End If
DoEvents
If InStr(1, pData, "|") > 0 Then
    arrTemp = Split(pData, "|")
End If
With comBarcode
    .CommandText = "sp_BarCodePrinter_Select"
    .Parameters("@SECTIONNAME") = pSection
    Set rstBarcode = .Execute
End With

If rstBarcode.RecordCount = 1 Then
    rstBarcode.MoveFirst
    tempStr = rstBarcode.Fields("PrinterCommand").Value
    For ctr = 0 To UBound(arrTemp)
        tempStr = Replace(tempStr, "<FIELD" & String(2 - Len(Trim(CStr(ctr))), "0") & Trim(CStr(ctr)) & ">", arrTemp(ctr))
    Next ctr
    tempStr = Replace(tempStr, Chr(209), "N")
    tempStr = Replace(tempStr, Chr(241), "n")
    tempStr = Replace(tempStr, Chr(34), "")
    tempStr = Replace(tempStr, "<COPY>", CopyOverride)
    Open rstBarcode.Fields("PrinterShareName").Value For Output As #1
    Print #1, tempStr
    Close #1
End If
End Sub

Public Sub ShowSettings()
    frmSettings.Show 1
End Sub

Private Sub Class_Initialize()
On Error GoTo errFound
    OpenConnection
With comBarcode
    .ActiveConnection = myConnection
    .CommandType = adCmdStoredProc
End With
errFound:
    If Err.Number = 3265 Then
    End If
End Sub

