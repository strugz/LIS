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

Public Enum ConnectionType
    ReceiveOnly = 0
    RecieveSend = 1
    ReceiveID = 2
End Enum

Private yStringData As String
Private yReadyToSave As Boolean
Private yCType As ConnectionType
Private TMessage As String
Private TotalMsgCount As String
Private MsgCount As Integer
Private AllMessage As String

Public Property Let StringData(ByVal vNewValue As String)
    yStringData = yStringData & vNewValue
End Property

Public Property Let ConnectType(ByVal vNewValue As ConnectionType)
    yCType = vNewValue
End Property

Private Sub processData(myCtype As ConnectionType)
Select Case myCtype
    Case 0
        If InStr(1, yStringData, Chr(2)) > 0 Then
            If InStr(1, yStringData, Chr(3)) > 0 Then
                If InStr(1, yStringData, Chr(2) & "01") > 0 Then
                    TMessage = Mid(yStringData, InStr(1, yStringData, Chr(2)) + 3, (InStr(1, yStringData, Chr(3)) - (InStr(1, yStringData, Chr(2)) + 3)) - 4)
                    TotalMsgCount = Val(Mid(yStringData, InStr(1, yStringData, Chr(2) & "01") - 2, 2))
                    MsgCount = 1
                    AllMessage = TMessage
                    yStringData = Mid(yStringData, InStr(1, yStringData, Chr(3)) + 1)
                Else
                    If MsgCount <> 0 Then
        '                tempMsgCount = MsgCount + 1
                        MsgCount = Val(Mid(yStringData, InStr(1, yStringData, Chr(2)) + 1, 2))
                        TMessage = TMessage & Mid(yStringData, InStr(1, yStringData, Chr(2)) + 3, (InStr(1, yStringData, Chr(3)) - (InStr(1, yStringData, Chr(2)) + 3)) - 4)
                        AllMessage = AllMessage & TMessage
        '                If tempMsgCount <> MsgCount Then
        '                    MsgCount = tempMsgCount
        '                End If
                        If TotalMsgCount = MsgCount Then
'                            processData AllMessage
                            AllMessage = ""
                            TMessage = ""
                            MsgCount = 0
                            TotalMsgCount = 0
'                            lblStatus.Caption = "Ready to receive data..."
                        End If
                        yStringData = Mid(yStringData, InStr(1, yStringData, Chr(3)) + 1)
                    End If
                End If
            End If
        End If
    Case 1
    Case 2
End Select
End Sub

Private Sub Class_Initialize()
    yReadyToSave = False
    yStringData = ""
    yCType = ReceiveOnly
End Sub

'
'Public Function segment_OBX(mess As String) As String
'Dim strtemp As String
'Dim StrDate As String
'Dim strEndString As String
'    If InStr(1, mess, "DATE") > 0 Then
'        StrDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
'    Else
'        StrDate = CStr(Now)
'    End If
'    StrDate = Format(StrDate, "YYYYMMddHHmmss")
'    strEndString = "||||||" & StrDate & "|HMX" & vbCr
'    strtemp = "OBX|1|ST|WBC||" & getStrResult(1, mess, "WBC") & "|x 10^3/uL||" & getStrResult(2, mess, "WBC") & strEndString
'
'    strtemp = strtemp & "OBX|3|ST|LYMPH%||" & getStrResult(1, mess, "LY%") & "|%||" & getStrResult(2, mess, "LY%") & strEndString
'    strtemp = strtemp & "OBX|4|ST|MONO%||" & getStrResult(1, mess, "MO%") & "|%||" & getStrResult(2, mess, "MO%") & strEndString
'    strtemp = strtemp & "OBX|2|ST|NEUT%||" & getStrResult(1, mess, "NE%") & "|%||" & getStrResult(2, mess, "NE%") & strEndString
'    strtemp = strtemp & "OBX|5|ST|EO%||" & getStrResult(1, mess, "EO%") & "|%||" & getStrResult(2, mess, "EO%") & strEndString
'    strtemp = strtemp & "OBX|6|ST|BASO%||" & getStrResult(1, mess, "BA%") & "|%||" & getStrResult(2, mess, "BA%") & strEndString
'
'    strtemp = strtemp & "OBX|7|ST|RBC||" & getStrResult(1, mess, "RBC") & "|x 10^6/uL||" & getStrResult(2, mess, "RBC") & strEndString
'    strtemp = strtemp & "OBX|8|ST|HGB||" & getStrResult(1, mess, "HGB") & "|g/dL||" & getStrResult(2, mess, "HGB") & strEndString
'    strtemp = strtemp & "OBX|9|ST|HCT||" & getStrResult(1, mess, "HCT") & "|%||" & getStrResult(2, mess, "HCT") & strEndString
'    strtemp = strtemp & "OBX|10|ST|MCV||" & getStrResult(1, mess, "MCV") & "|fL||" & getStrResult(2, mess, "MCV") & strEndString
'    strtemp = strtemp & "OBX|11|ST|MCH||" & getStrResult(1, mess, "MCH") & "|pg||" & getStrResult(2, mess, "MCH") & strEndString
'    strtemp = strtemp & "OBX|12|ST|MCHC||" & getStrResult(1, mess, "MCHC") & "|g/dL||" & getStrResult(2, mess, "MCHC") & strEndString
'    strtemp = strtemp & "OBX|14|ST|PLT||" & getStrResult(1, mess, "PLT") & "|x 10^3uL||" & getStrResult(2, mess, "PLT") & strEndString
'
'    strtemp = strtemp & "OBX|13|ST|RDW-CV(%)||" & getStrResult(1, mess, "RDW") & "|%||" & getStrResult(2, mess, "RDW") & strEndString
'    strtemp = strtemp & "OBX|15|ST|MPV(fL)||" & getStrResult(1, mess, "MPV") & "|fL||" & getStrResult(2, mess, "MPV") & strEndString
'    '~*~*~*~*~*~* OTHERS ~*~*~*~*~*~*~*~*
'    'strtemp = strtemp & "OBX|16|ST|LYMPH#||" & getStrResult(1, mess, "LY#") & "|x 10^3/uL||" & getStrResult(2, mess, "LY#") & strEndString
'    'strtemp = strtemp & "OBX|17|ST|MONO#||" & getStrResult(1, mess, "MO#") & "|x 10^3/uL||" & getStrResult(2, mess, "MO#") & strEndString
'    'strtemp = strtemp & "OBX|18|ST|NEUT#||" & getStrResult(1, mess, "NE#") & "|x 10^3/uL||" & getStrResult(2, mess, "NE#") & strEndString
'    'strtemp = strtemp & "OBX|19|ST|EO#||" & getStrResult(1, mess, "EO#") & "|x 10^3/uL||" & getStrResult(2, mess, "EO#") & strEndString
'    'strtemp = strtemp & "OBX|20|ST|BASO#||" & getStrResult(1, mess, "BA#") & "|x 10^3/uL||" & getStrResult(2, mess, "BA#") & strEndString
'
'    'strtemp = strtemp & "OBX|21|ST|RDW-SD(fL)||" & Val(Mid(mess, InStr(1, mess, "WBC") + 4, 5)) & "|fL||" & Mid() & strEndString
'    'strtemp = strtemp & "OBX|21|ST|PDW(fL)||" & getStrResult(1, mess, "PDW") & "|fL||" & getStrResult(2, mess, "PDW") & strEndString
'    'strtemp = strtemp & "OBX|22|ST|P-LCR(%)||" & Val() & "|%||" & Mid() & strEndString
'    segment_OBX = strtemp
'End Function
'
