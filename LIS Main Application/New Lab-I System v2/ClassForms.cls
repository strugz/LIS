VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClassForms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents myConnection As ADODB.Connection
Attribute myConnection.VB_VarHelpID = -1

'cForms.ShowHSendWait tDetails, TransData

Public Function showInputBox(mTitle As String, Optional mTop As Integer, Optional mLeft As Integer, Optional mValue As String = "", Optional mMaxLength As Integer = 0, Optional mUpCase As Boolean = False, Optional Mask As Boolean = False) As String
With frmInputBox
    If mTop <> 0 Then .wTop = mTop
    If mLeft <> 0 Then .wLeft = mLeft
    .wTitle = mTitle
    .wValue = mValue
    .wMaxLength = mMaxLength
    .wUpcase = mUpCase
    .wMask = Mask
    .Show 1
    showInputBox = frmSearchVal
End With
End Function

Public Sub showInstrumentRun(mSampleID As String, mInstrumentId As String, mHostId As String, mSpecimen As String)
If Len(Trim(mInstrumentId)) > 0 Then
    With frmInstrumentRun
        .wSampleID = mSampleID
        .wInstrumentID = mInstrumentId
        .wHostID = mHostId
        .wSpecimen = mSpecimen
        .Show 1
    End With
Else
    MsgBox "No Instrument Selected.", vbInformation + vbOKOnly, "Instrument Run"
End If
End Sub

Public Sub ShowSpecimenTrack(msg As String)
    With frmSpecimenTracking
        .Lists = msg
        .Show 1
    End With
End Sub

Public Property Let wInstrumentID(ByVal vNewValue As String)
    InstrumentID = vNewValue
End Property

Public Function SelectUserRights() As String
    ReturnValue = ""
    frmSelectUserRights.Show 1
    SelectUserRights = ReturnValue
End Function

Public Function ShowSpecimenReqCheckin(xRequestID As String) As String
ReturnValue = ""
With frmSpecimenReqCheckIn
    .wRequestID = xRequestID
    If Not .Visible Then .Show 1
End With
ShowSpecimenReqCheckin = ReturnValue
ReturnValue = ""
End Function

Private Sub myConnection_WillConnect( _
ConnectionString As String, _
UserID As String, _
Password As String, _
Options As Long, _
adStatus As ADODB.EventStatusEnum, _
ByVal pConnection As ADODB.Connection)
    DBLOGmsg "Connecting to Database..."
End Sub

Private Sub myConnection_Disconnect( _
adStatus As ADODB.EventStatusEnum, _
ByVal pConnection As ADODB.Connection)
DBLOGmsg "Disconnected"
End Sub

Private Sub myConnection_InfoMessage( _
ByVal pError As ADODB.Error, _
adStatus As ADODB.EventStatusEnum, _
ByVal pConnection As ADODB.Connection)
DBLOGmsg "Info Message: " & pError.Description
End Sub

Private Sub myConnection_ConnectComplete( _
ByVal pError As ADODB.Error, _
adStatus As ADODB.EventStatusEnum, _
ByVal pConnection As ADODB.Connection)
If adStatus = adStatusErrorsOccurred Then
DBLOGmsg pError.Description
Else
DBLOGmsg "Connection succeeded in " & _
pConnection.DefaultDatabase
End If
End Sub

Private Sub myConnection_ExecuteComplete( _
ByVal RecordsAffected As Long, _
ByVal pError As ADODB.Error, _
adStatus As ADODB.EventStatusEnum, _
ByVal pCommand As ADODB.Command, _
ByVal pRecordset As ADODB.Recordset, _
ByVal pConnection As ADODB.Connection)
Dim sObjects As String
If adStatus = adStatusErrorsOccurred Then
    Select Case pError
        Case "Connection failure", "[DBNETLIB][ConnectionWrite (send()).]General network error. Check your network documentation."
            If Err.Number <> 0 Then
                DBLOGmsg pError.Description
                frmSending.Show 1
                Resume
            End If
    End Select
Else
    DBLOGmsg pCommand.CommandText
End If
End Sub

Private Sub DBLOGmsg(LogMsg As String)
Dim mComLogFile As Object
On Error GoTo errFound
'    If Len(Dir(App.Path & "\DBLogger", vbDirectory)) = 0 Then
'        fsoFiles.CreateFolder App.Path & "\DBLogger"
'    End If
    Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\DBLogger.txt", 8, True)
    mComLogFile.Write Format(Now, "yyyyMMddHHmmss ") & LogMsg & vbCrLf
    mComLogFile.Close
errFound:
    If Err.Number <> 0 Then
        Exit Sub
    End If
End Sub

Public Sub ShowHSendWait(mMsg As String, mTransdata As String)
With frmSending
    .wMsg = mMsg
    .wTransData = mTransdata
    .Show 1
End With
End Sub

Public Sub ShowHSendAck(mResponse As String)
Dim strCmd As String
Dim arrRes() As String
If frmSending.Visible Then
    frmSending.wResponse = mResponse
Else
    Unload frmSending
End If
End Sub

Public Function ShowInstrument(mSection As String) As String
With frmSelectInstrument
    .wSectionCode = mSection
    .Show 1
End With
ShowInstrument = ReturnValue
ReturnValue = ""
End Function


