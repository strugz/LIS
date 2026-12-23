VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Parser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Public Event ProcessPost(mTrans As String, MyMessage As String, IdxPort As Integer)
Private Obj_Receiver As Object
Private Obj_Name As String

Public Sub OpenSiteEditor(mTestIP As String, mTestPort As String)
myTestIP = mTestIP
mTestPort = mTestPort
frmWebSiteEditor.Show 1
End Sub

Public Property Let ConnectionString(ByVal vNewValue As String)
    sdConnectionString = vNewValue
    If Len(Trim(sdConnectionString)) > 0 Then
        OpenSourceDB
    End If
End Property

Public Property Let wLocalIP(ByVal vNewValue As String)
    localIP = vNewValue
End Property

Public Property Let wWebsocketPort(ByVal vNewValue As String)
    websocketport = vNewValue
End Property

Private Sub Class_Initialize()
    OpenSourceDB
End Sub

Public Function OpenPage(mPageRequest As String, Optional mRequester As String, Optional SessionID As String, Optional NoResponseHeader As Boolean = False, Optional InDexPort As Integer = 0) As String
Dim tempStr As String
Dim tReferer As String
Dim tempResponse As String
Dim tempPageRequest As String
tempPageRequest = GetPageRequest(mPageRequest, False, InDexPort, False)
tempStr = LoadTemplateValues(tempPageRequest, , mRequester, GetPageRequest(mPageRequest, True, InDexPort), tReferer, InDexPort)
If tempStr = "AUTH_ERROR" Then
    OpenPage = tempStr
Else
    tempResponse = ""
    tReferer = Trim(GetFieldValues(mPageRequest, "REFERER"))
    If Right(tReferer, 1) = "/" Then
        tReferer = Left(tReferer, Len(tReferer) - 1)
    End If
    tempPageRequest = GetPageRequest(mPageRequest, , InDexPort)
    tReferer = tReferer & tempPageRequest
    If Format(HTMLheaderValues(mPageRequest, "Expect"), ">") = "100-CONTINUE" And Len(PendingMessage) = 0 Then
        tempResponse = "HTTP/1.1 100 Continue" & vbCrLf & vbCrLf
        PendingMessage = mPageRequest
    Else
        mPageRequest = PendingMessage & mPageRequest
        PendingMessage = ""
    End If
    If Len(Trim(tempStr)) > 0 Then
        If NoResponseHeader Then
            OpenPage = tempResponse & tempStr
        Else
            OpenPage = tempResponse & ProcessHeaders(mPageRequest, tempStr)
        End If
    Else
        OpenPage = tempResponse
    End If
End If
End Function

Private Function ProcessHeaders(RequestHeader As String, preProcPage As String) As String
Dim tempHeader As String
Dim arrTemp() As String
Dim ctr As Long
Dim NewProcPage As String
NewProcPage = preProcPage
arrTemp = Split(Replace(preProcPage, vbLf, ""), vbCr)
tempHeader = "" '"HTTP/1.1 200 OK" & vbCrLf
For ctr = 0 To UBound(arrTemp)
    If Len(Trim(arrTemp(ctr))) > 0 And InStr(1, arrTemp(ctr), "{") > 0 And InStr(1, arrTemp(ctr), "}") > 0 Then
        If UCase(Mid(Trim(arrTemp(ctr)), 1, InStr(1, arrTemp(ctr), "{") - 1)) = "HEADER" Then
            tempHeader = tempHeader & Mid(Trim(arrTemp(ctr)), InStr(1, arrTemp(ctr), "{") + 1, InStr(1, arrTemp(ctr), "}") - InStr(1, arrTemp(ctr), "{") - 1) & vbCrLf
            NewProcPage = Replace(NewProcPage, arrTemp(ctr), "")
            If Asc(Left(NewProcPage, 1)) = 13 Then
                NewProcPage = Mid(NewProcPage, 2)
            End If
            If Asc(Left(NewProcPage, 1)) = 10 Then
                NewProcPage = Mid(NewProcPage, 2)
            End If
        End If
    Else
        Exit For
    End If
Next ctr
tempHeader = tempHeader & "Access-Control-Allow-Origin:" & HTMLheaderValues(RequestHeader, "Origin") & vbCrLf
tempHeader = tempHeader & "Connection: keep-alive"

ProcessHeaders = AppendHeader(NewProcPage, tempHeader)
End Function

Public Function SavePostRequest(mRequest As String) As String

End Function

Private Function HTMLheaderValues(mHeader As String, mFieldName As String) As String
Dim tempStr As String
Dim arrHeader() As String
Dim ctr As Integer
arrHeader = Split(mHeader, vbCrLf)
tempStr = ""
For ctr = 0 To UBound(arrHeader)
    If UCase(Left(arrHeader(ctr), Len(mFieldName))) = UCase(mFieldName) Then
        If InStr(1, arrHeader(ctr), ":") > 0 Then
            tempStr = Trim(Mid(arrHeader(ctr), InStr(1, arrHeader(ctr), mFieldName, vbTextCompare) + Len(mFieldName) + 1))
        End If
        Exit For
    End If
Next ctr
If InStr(1, tempStr, ",") > 0 Then
    HTMLheaderValues = Mid(tempStr, 1, InStr(1, tempStr, ",") - 1)
Else
    HTMLheaderValues = tempStr
End If
End Function

Public Function GetPageRequest(mPageRequest As String, Optional ReturnPost As Boolean = False, Optional mIndex As Integer = 0, Optional mRaiseEvent As Boolean = True) As String
Dim arrSegment() As String
Dim tempStr As String
Dim tempCtr As Integer
Dim tempParam As String
If InStr(1, mPageRequest, " ") > 0 Then
    Select Case Trim(Mid(mPageRequest, 1, InStr(1, mPageRequest, " ")))
        Case "GET", "OPTIONS"
            arrSegment = Split(Mid(mPageRequest, 1, InStr(1, mPageRequest, vbCr)), " ")
            If Len(arrSegment(1)) > 1 Then
                tempStr = Replace(arrSegment(1), "%20", " ")
                If Right(tempStr, 1) = "?" Then
                    tempStr = Left(tempStr, Len(tempStr) - 1)
                End If
            Else
                tempStr = "index"
            End If
        Case "POST"
            arrSegment = Split(Mid(mPageRequest, 1, InStr(1, mPageRequest, vbCr)), " ")
            If Len(arrSegment(1)) > 1 Then
                tempStr = Replace(arrSegment(1), "%20", " ")
                If Right(tempStr, 1) = "?" Then
                    tempStr = Left(tempStr, Len(tempStr) - 1)
                End If
            Else
                tempStr = "index"
            End If
            
            tempParam = GetFieldValues(mPageRequest, "Content-Length:")
            If IsNumeric(tempParam) Then
                tempCtr = Val(tempParam)
                tempParam = Right(mPageRequest, tempCtr)
                If Not ReturnPost And mRaiseEvent Then
                    RaiseProcessPostEvent "MAKEPDF", tempParam, mIndex
                End If
            End If
            If ReturnPost Then
                tempStr = tempParam
            Else
                tempStr = tempStr & "?" & tempParam
            End If
        Case Else
    End Select
Else
    tempStr = ""
End If
GetPageRequest = tempStr
End Function

Public Function GetLWP() As String
Dim sFName As String
Dim tempStr As String
sFName = Dir$(App.Path & "\PROFILE\*.LWP")
While Len(sFName)
    If Len(tempStr) = 0 Then
        tempStr = sFName
    Else
        tempStr = tempStr & "^" & sFName
    End If
   sFName = Dir$()
Wend
GetLWP = tempStr
End Function

Public Property Let DefaultProfile(ByVal vNewValue As String)
    mDefaultProfile = vNewValue
    OpenProfileConnection App.Path & "\PROFILE\" & mDefaultProfile
    ExtractResources
End Property

Public Sub CloseSourceDB()
    If sdConnection.State = 1 Then sdConnection.Close
End Sub

Public Property Get Receiver() As Object
    Set Receiver = Obj_Receiver
End Property

Public Property Set Receiver(ByVal vNewValue As Object)
    Set Obj_Receiver = vNewValue
End Property

Public Property Get ObjName() As String
    ObjName = Obj_Name
End Property

Public Property Let ObjName(ByVal vNewValue As String)
    Obj_Name = vNewValue
End Property

Friend Sub RaiseProcessPostEvent(mTrans As String, MyMessage As String, IdxPort As Integer)
    If Receiver Is Nothing Then
        RaiseEvent ProcessPost(mTrans, MyMessage, IdxPort)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "ProcessPost", VbMethod, mTrans, MyMessage, IdxPort
    End If
End Sub
