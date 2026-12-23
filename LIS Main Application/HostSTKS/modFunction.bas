Attribute VB_Name = "modFunction"
Option Explicit
Public Const InstrumentID = "STKS"
Public Const UseDLDate = False

Public Sub EmbossText(myForm As Form)
Dim ctr As Integer
Dim count As Integer
Dim canResume As Boolean
canResume = True
On Error GoTo errFound
myForm.fraHeader.BackColor = Val(GetSetting("Medsys Forms", "FormColor", "HeaderFrame", CStr(vbActiveTitleBar)))
canResume = True
myForm.lblHeader(0).Font = GetSetting("Medsys Forms", "FormColor", "HeaderFont", "Arial")
'myForm.lblHeader(0).FontSize = Val(GetSetting("Medsys Forms", "FormColor", "HeaderFontSize", "14"))

If canResume Then
    myForm.lblHeader(0).Top = 270
    myForm.lblHeader(0).Font = "Arial"
    myForm.lblHeader(0).FontItalic = False
    For ctr = 1 To 3
        Load myForm.lblHeader(ctr)
        If CInt((GetSetting("MedsysApps", "Application", "EmbossTitle", "1"))) = 1 Then myForm.lblHeader(ctr).Visible = True Else myForm.lblHeader(ctr).Visible = False
    Next
    myForm.lblHeader(1).Left = myForm.lblHeader(0).Left - 10
    myForm.lblHeader(1).Top = myForm.lblHeader(0).Top - 10
    myForm.lblHeader(1).ForeColor = vb3DLight
    myForm.lblHeader(2).Left = myForm.lblHeader(0).Left + 10
    myForm.lblHeader(2).Top = myForm.lblHeader(0).Top + 10
    myForm.lblHeader(2).ForeColor = vb3DDKShadow
    myForm.lblHeader(3).Left = myForm.lblHeader(0).Left + 20
    myForm.lblHeader(3).Top = myForm.lblHeader(0).Top + 20
    myForm.lblHeader(3).ForeColor = vb3DShadow
    myForm.lblHeader(0).ForeColor = Val(GetSetting("Medsys Forms", "FormColor", "LabelHeader", vbActiveTitleBar))
Else
    canResume = True
End If
ctr = 0
count = myForm.lblLabels.UBound
If canResume Then
    Do While ctr <= count
        myForm.lblLabels(ctr).ForeColor = Val(GetSetting("Medsys Forms", "FormColor", "InputLabels", CStr(vbButtonText)))
        ctr = ctr + 1
    Loop
Else
    canResume = True
End If
ctr = 0
count = myForm.fraBody.UBound
If canResume Then
    Do While ctr <= count
        myForm.fraBody(ctr).ForeColor = Val(GetSetting("Medsys Forms", "FormColor", "FrameFontColor", CStr(vbButtonText)))
        myForm.fraBody(ctr).BackColor = Val(GetSetting("Medsys Forms", "FormColor", "BodyFrame", CStr(vbButtonFace)))
        ctr = ctr + 1
    Loop
End If
errFound:
    If Err = 438 Then
        canResume = False
        Resume Next
    End If
End Sub

Public Sub highLight()
    With Screen.ActiveForm
        If (TypeOf .ActiveControl Is TextBox) Then
            .ActiveControl.SelStart = 0
            .ActiveControl.SelLength = Len(.ActiveControl)
        End If
    End With
End Sub

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant, Optional mResultDate As String) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim tempStr As String
Dim strSql As String
Dim StrDate As String
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit          Error          " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    If UseDLDate Then StrDate = mResultDate Else StrDate = formatDT(myResults2(14), 1) & " " & formatDT(myResults2(14), 2)
    DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & myResults2(6) & String(14 - Len(myResults2(6)), " ") _
            & myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
Next ctr1
tempStr = "Name: " & OtherInfo(2) & vbCrLf & _
            "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate: " & StrDate & vbCrLf & _
            "Instrument ID: " & OtherInfo(1) & vbCrLf
DisplayResult2Text = tempStr & DisplayResult2Text & String(56, "-") & vbCrLf
End Function

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
temp(1) = Mid(DTstr, 13, 2)
temp(2) = Mid(DTstr, 11, 2)
temp(3) = Mid(DTstr, 9, 2)
temp(4) = Mid(DTstr, 7, 2)
temp(5) = Mid(DTstr, 5, 2)
temp(6) = Mid(DTstr, 1, 4)
tempDate = temp(5) & "/" & temp(4) & "/" & temp(6)
tempTime = temp(3) & ":" & temp(2) & ":" & temp(1)
Select Case myDTdef
    Case 1
        formatDT = Format$(tempDate, "mmmm dd, yyyy")
    Case 2
        formatDT = Format(tempTime, "h:mm:ss AMPM")
    Case 3
        formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
End Select
End Function
