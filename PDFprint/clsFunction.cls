VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsFunction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents cReportSection As CRAXDRT.Section
Attribute cReportSection.VB_VarHelpID = -1
Public WithEvents cReportSection2 As CRAXDRT.Section
Attribute cReportSection2.VB_VarHelpID = -1


Private Sub cReportSection_Format(ByVal pFormattingInfo As Object)
Dim bmp As StdPicture
On Error Resume Next
With cReportSection.ReportObjects
    If SaveSignatureID(.Item(ReportSectionSignature1(ReportCurrentIndex)).Value, True) Then
        If ReportSectionSignature1(ReportCurrentIndex) > 0 Then
            Set bmp = LoadPicture(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & .Item(ReportSectionSignature1(ReportCurrentIndex)).Value & ".gif")
            Set .Item(ReportSectionObjIndex1(ReportCurrentIndex)).FormattedPicture = bmp
        End If
    End If
    SaveSignatureID
End With
End Sub

Private Sub cReportSection2_Format(ByVal pFormattingInfo As Object)
Dim bmp As StdPicture
On Error Resume Next
With cReportSection2.ReportObjects
    If SaveSignatureID(.Item(ReportSectionSignature2(ReportCurrentIndex)).Value, False) Then
        If ReportSectionSignature2(ReportCurrentIndex) > 0 Then
            Set bmp = LoadPicture(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & .Item(ReportSectionSignature2(ReportCurrentIndex)).Value & ".gif")
            Set .Item(ReportSectionObjIndex2(ReportCurrentIndex)).FormattedPicture = bmp
        End If
    End If
    SaveSignatureID
End With
End Sub

'Public Sub InitDatabase(mServer As String, mUserName As String, mPassword As String, mDataBase As String, mSSPI As Boolean)
'
'End Sub
