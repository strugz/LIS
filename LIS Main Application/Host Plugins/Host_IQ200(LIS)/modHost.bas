Attribute VB_Name = "modHost"
Option Explicit
Public Const Exams As String = "BLD,BIL,URO,KET,GLU,PRO,NIT,LEU,PH,SG,COL,CLA,ART,RBC,DRBC,WBC,WBCC,BACT,BYST,HYST,SQEP,TREP,REEP,OVFB,FAT,MUCS,RBCC,SPRM,TRCH,NSE,UNCC,HYAL,EPIC,WBCT,RBCT,GRAN,CELL,BROAD,FATC,WAXY,UNCX,TPO4,CAOX,CAPH,CACB,URIC,LEUC,CYST,TYRO,AMOR,UNCL,ASA," ',ASP"BLD,KET,WBCC,LEUC,CYST,TYRO,AMOR,UNCL,URIC,"
'Public Const mInstrumentID = "IQ200"
Public Const mMessageFormat = "STXETX"
Public Const mSectionCode = "CHEM"
Public mInstrumentID As String
Public mQuerymode As Boolean
Public mAck As String
Public PingMode As Boolean
Public SendMode As Boolean
Public MessageSave As String
Public WaitAck As Boolean
Public SampleID As String
Public HasResultToProcess As Boolean
Public ResultRaw As String
Public RequestBlock As Integer
Public SampleIDOnprocess As String
Public SampleIdValues As String
Public QueryToSend As String

'Public Const mQuerymode = True
Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempstr As String
Temp(1) = Mid(DTstr, 13, 2)
Temp(2) = Mid(DTstr, 11, 2)
Temp(3) = Mid(DTstr, 9, 2)
Temp(4) = Mid(DTstr, 7, 2)
Temp(5) = Mid(DTstr, 5, 2)
Temp(6) = Mid(DTstr, 1, 4)
tempDate = Temp(5) & "/" & Temp(4) & "/" & Temp(6)
tempTime = Temp(3) & ":" & Temp(2) & ":" & Temp(1)
Select Case myDTdef
    Case 1
        formatDT = Format$(tempDate, "mmmm dd, yyyy")
    Case 2
        formatDT = Format(tempTime, "h:mm:ss AMPM")
    Case 3
        formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
End Select
End Function

Public Function getStrResult(mArg As Byte, mess As String, searchString As Variant)
Dim myValues(1 To 4) As String
Dim partString As String
Dim startpoint As Integer
Dim ctr As Integer
myValues(1) = ""
myValues(2) = ""
myValues(3) = ""
myValues(4) = ""
partString = ""
ctr = 0

If searchString = "ID=" Or searchString = "SID=" Then
startpoint = InStr(1, mess, searchString)
Else
startpoint = InStr(1, mess, "Key=" & Chr(34) & searchString & Chr(34)) + 5
End If

    If startpoint > 5 Then
 
        Do While (Mid(mess, startpoint + ctr, 1) <> "<")
            partString = partString + Mid(mess, startpoint + ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Trim(Replace(partString, searchString & String(6 - Len(searchString) - 1, " ") & ",", ""))
        ctr = 1
           
        If InStr(1, partString, ">") > 0 Then
                myValues(1) = Trim(Mid(partString, InStr(1, partString, ">") + 1, Len(partString)))
        End If
        
        If InStr(1, partString, "NR=") > 0 Then
                myValues(2) = Trim(Mid(partString, InStr(1, partString, "NR=") + 3, InStr(1, partString, ">") - (InStr(1, partString, "NR=") + 3)))
                
                'myValues(2) = Trim(Mid(partString, InStr(1, partString, "NR=") + 4, InStr(1, partString, " ")))
        End If
        
        If mArg = 3 Then
            If InStr(1, partString, "ID=") > 0 Then
                    myValues(3) = Trim(Mid(partString, InStr(1, partString, "ID=") + 3, InStr(1, partString, "SID=") - (InStr(1, partString, "ID=") + 3)))
            End If
        ElseIf mArg = 4 Then
            If InStr(1, partString, "ID=") > 0 Then
                    'myValues(3) = Trim(Mid(partString, InStr(1, partString, "SID=") + 4, InStr(1, partString, "OP=") - (InStr(1, partString, "SID=") + 4)))
             myValues(4) = Trim(Mid(partString, InStr(1, partString, "ID=") + 4, InStr(1, partString, "SID=") - (InStr(1, partString, "ID=") + 4)))
            End If
        End If
               
    End If
    
    
    Dim tmpmyValues As String
    
    
    tmpmyValues = Replace(myValues(mArg) & "", """", "")
 
     
    If tmpmyValues = "[none]" Or tmpmyValues = "none" Then
        getStrResult = "NONE"
    Else
        getStrResult = Replace(tmpmyValues & "", """", "")
        getStrResult = Replace(getStrResult, "&lt;", "<")
        getStrResult = Replace(getStrResult, "&gt;", ">")
        If InStr(1, getStrResult, " ") > 0 Then
            If InStr(1, getStrResult, "VERY RARE", vbTextCompare) > 0 Then
                getStrResult = "VERY RARE"
            Else
                getStrResult = Trim(Mid(getStrResult, 1, InStr(1, getStrResult, " ")))
            End If
        End If
    End If
    
End Function

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim tempstr As String
Dim strSql As String
If msgHL7format = "ERRCONV" Then
    Exit Function
End If
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
If Len(Trim(msgHL7format)) > 0 Then
    DisplayResult2Text = DisplayResult2Text & "Exam       Result           Unit         " & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "---------- ---------------- -------------" & vbCrLf
    For ctr1 = 0 To counter
        myResults2 = Split(myResults(ctr1), "|")
   
        DisplayResult2Text = DisplayResult2Text _
                & myResults2(3) & String(11 - Len(myResults2(3)), " ") _
                & myResults2(5) & String(17 - Len(myResults2(5)), " ") _
                & myResults2(8) & String(11 - Len(myResults2(8)), " ") & vbCrLf
    Next ctr1
    tempstr = "Sample Number: " & OtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
Else
    tempstr = ""
    
    
End If
End Function


