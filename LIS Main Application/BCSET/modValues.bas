Attribute VB_Name = "modValues"
Option Explicit

Public Const myKey = "3BlindMice"
Public InstrumentID As String
Public MessageFormat As String
Public SectionCode As String
Public MsgDef As Object

Public DBServerType As String
Public DBUserName As String
Public DBPassword As String
Public DBDatabase As String
Public DBSchema As String
Public DBServer As String
Public DBConnectionString As String
Public DBSSPI As String
Public DBProvider As String

Public Blowfish As New clsBlowfish
Public myConnection As New ADODB.Connection
Public comBarcode As New ADODB.Command

Public HostRE As Object
Public isDBconnected As Boolean

Private Declare Function GetComputerName Lib "kernel32" Alias _
"GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Public ReturnCopy As String

Public Function ComputerName() As String
Dim buffer As String * 512, length As Long
length = Len(buffer)
If GetComputerName(buffer, length) Then
ComputerName = Left$(buffer, length)
End If
End Function

Public Sub OpenConnection()
On Error GoTo errFound
    GetDBSettings2
    If myConnection.State = 0 Then
        myConnection.ConnectionString = DBConnectionString
        myConnection.ConnectionTimeout = 30
        myConnection.CursorLocation = adUseClient
        myConnection.Open
    End If
'    myConnection.Properties("Jet OLEDB:Max Locks Per File") = 500000
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                MsgBox "Unable to connect to server" & vbCrLf & vbCrLf & "Please check database settings.", vbExclamation + vbOKOnly, App.ProductName
            Case Else
                MsgBox Err.Description & vbCrLf & "Please Contact your Systems Administrator.", vbExclamation + vbOKOnly, App.ProductName
        End Select
        isDBconnected = False
    Else
        isDBconnected = True
    End If
End Sub
Public Sub GetDBSettings2()
Dim ProfileNames As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
Dim mDefaultProfile As String
If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
    ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", ""), myKey, True)
Else
    ProfileNames = ""
End If
If Len(Trim(GetSetting("LMS", "DBSettings", "DefaultProfile", ""))) > 0 Then
    mDefaultProfile = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", ""), myKey, True)
End If

If mDefaultProfile = "[STANDALONE]" Then
    DBServer = "(LOCALDB)\MSSQLLOCALDB"
    DBUserName = ""
    DBPassword = ""
    DBDatabase = "LABORATORY"
    DBServerType = "MSSQL SERVER"
    DBSSPI = "1"
    DBProvider = "SQLNCLI11.1"
    DBConnectionString = "Provider=" & DBProvider & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;"
    
    SaveSetting "LMS", "DBSettings", "ServerType", Blowfish.EncryptString("MSSQL SERVER", myKey, True)
    If Len(Trim(DBUserName)) > 0 Then SaveSetting "LMS", "MSSQL", "UserName", Blowfish.EncryptString(DBUserName, myKey, True) Else SaveSetting "LMS", "MSSQL", "UserName", ""
    If Len(Trim(DBPassword)) > 0 Then SaveSetting "LMS", "MSSQL", "Password", Blowfish.EncryptString(DBPassword, myKey, True) Else SaveSetting "LMS", "MSSQL", "Password", ""
    If Len(Trim(DBDatabase)) > 0 Then SaveSetting "LMS", "MSSQL", "Database", Blowfish.EncryptString(DBDatabase, myKey, True) Else SaveSetting "LMS", "MSSQL", "Database", ""
    If Len(Trim(DBServer)) > 0 Then SaveSetting "LMS", "MSSQL", "Server", Blowfish.EncryptString(DBServer, myKey, True) Else SaveSetting "LMS", "MSSQL", "Server", ""
    If Len(Trim(DBSSPI)) > 0 Then SaveSetting "LMS", "MSSQL", "SSPI", Blowfish.EncryptString(DBSSPI, myKey, True) Else SaveSetting "LMS", "MSSQL", "SSPI", "0"
Else
    If Len(Trim(ProfileNames)) > 0 Then
        arrProfile = Split(ProfileNames, "|")
        For ctr = 0 To UBound(arrProfile)
            If InStr(1, arrProfile(ctr), "^") > 0 Then
                arrProfileVal = Split(arrProfile(ctr), "^")
                If Trim(arrProfileVal(0)) = Trim(mDefaultProfile) Then
                    DBServer = arrProfileVal(1)
                    DBUserName = arrProfileVal(2)
                    DBPassword = arrProfileVal(3)
                    DBDatabase = arrProfileVal(4)
                    DBServerType = "MSSQL SERVER"
                    DBSSPI = arrProfileVal(6)
                    If Val(arrProfileVal(6)) = 1 Then
                        Select Case arrProfileVal(8)
                            Case "SQLNCLI11.1"
                                DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;"
                                DBProvider = arrProfileVal(8)
                            Case "SQLOLEDB"
                                DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                                DBProvider = arrProfileVal(8)
                            Case Else
                                DBConnectionString = "Provider=SQLOLEDB;Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                                DBProvider = "SQLOLEDB"
                        End Select
                    Else
                        DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
                        DBProvider = "SQLOLEDB"
                    End If
    
                    SaveSetting "LMS", "DBSettings", "ServerType", Blowfish.EncryptString("MSSQL SERVER", myKey, True)
                    If Len(Trim(DBUserName)) > 0 Then SaveSetting "LMS", "MSSQL", "UserName", Blowfish.EncryptString(DBUserName, myKey, True) Else SaveSetting "LMS", "MSSQL", "UserName", ""
                    If Len(Trim(DBPassword)) > 0 Then SaveSetting "LMS", "MSSQL", "Password", Blowfish.EncryptString(DBPassword, myKey, True) Else SaveSetting "LMS", "MSSQL", "Password", ""
                    If Len(Trim(DBDatabase)) > 0 Then SaveSetting "LMS", "MSSQL", "Database", Blowfish.EncryptString(DBDatabase, myKey, True) Else SaveSetting "LMS", "MSSQL", "Database", ""
                    If Len(Trim(DBServer)) > 0 Then SaveSetting "LMS", "MSSQL", "Server", Blowfish.EncryptString(DBServer, myKey, True) Else SaveSetting "LMS", "MSSQL", "Server", ""
                    If Len(Trim(DBSSPI)) > 0 Then SaveSetting "LMS", "MSSQL", "SSPI", Blowfish.EncryptString(DBSSPI, myKey, True) Else SaveSetting "LMS", "MSSQL", "SSPI", "0"
                    
                    Exit For
                End If
            End If
        Next ctr
    End If
End If
End Sub

Public Sub GetDBSettings()
Dim tempStr As String
Dim ProfileNames As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
Dim mDefaultProfile As String
If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
    ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", ""), myKey, True)
Else
    ProfileNames = ""
End If
If Len(Trim(GetSetting("LMS", "DBSettings", "DefaultProfile", ""))) > 0 Then
    mDefaultProfile = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", ""), myKey, True)
Else
    mDefaultProfile = "AUTOSERVER"
End If
If Len(Trim(ProfileNames)) > 0 Then
    arrProfile = Split(ProfileNames, "|")
    For ctr = 0 To UBound(arrProfile)
        If InStr(1, arrProfile(ctr), "^") > 0 Then
            arrProfileVal = Split(arrProfile(ctr), "^")
            If Trim(arrProfileVal(0)) = Trim(mDefaultProfile) Then
                DBServer = arrProfileVal(1)
                DBUserName = arrProfileVal(2)
                DBPassword = arrProfileVal(3)
                DBDatabase = arrProfileVal(4)
                DBServerType = "MSSQL SERVER"
                DBSSPI = arrProfileVal(6)
                DBProvider = arrProfileVal(8)
                If Val(arrProfileVal(6)) = 1 Then
                    Select Case arrProfileVal(8)
                        Case "SQLNCLI11.1"
                            DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;"
                        Case "SQLOLEDB"
                            DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                        Case Else
                            DBConnectionString = "Provider=SQLOLEDB;Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                    End Select
                Else
                    DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
                End If

                SaveSetting "LMS", "DBSettings", "ServerType", Blowfish.EncryptString("MSSQL SERVER", myKey, True)
                If Len(Trim(DBUserName)) > 0 Then SaveSetting "LMS", "MSSQL", "UserName", Blowfish.EncryptString(DBUserName, myKey, True) Else SaveSetting "LMS", "MSSQL", "UserName", ""
                If Len(Trim(DBPassword)) > 0 Then SaveSetting "LMS", "MSSQL", "Password", Blowfish.EncryptString(DBPassword, myKey, True) Else SaveSetting "LMS", "MSSQL", "Password", ""
                If Len(Trim(DBDatabase)) > 0 Then SaveSetting "LMS", "MSSQL", "Database", Blowfish.EncryptString(DBDatabase, myKey, True) Else SaveSetting "LMS", "MSSQL", "Database", ""
                If Len(Trim(DBServer)) > 0 Then SaveSetting "LMS", "MSSQL", "Server", Blowfish.EncryptString(DBServer, myKey, True) Else SaveSetting "LMS", "MSSQL", "Server", ""
                If Len(Trim(DBSSPI)) > 0 Then SaveSetting "LMS", "MSSQL", "SSPI", Blowfish.EncryptString(DBSSPI, myKey, True) Else SaveSetting "LMS", "MSSQL", "SSPI", "0"
                
                Exit For
            End If
        End If
    Next ctr
End If


tempStr = GetSetting("LMS", "DBSettings", "ServerType", Blowfish.EncryptString("LOCAL DATABASE", myKey, True))
If Len(Trim(tempStr)) > 0 Then
    DBServerType = Blowfish.DecryptString(tempStr, myKey, True)
Else
    DBServerType = "LOCAL DATABASE"
End If
Select Case DBServerType
    Case "MSSQL SERVER"
        tempStr = GetSetting("LMS", "MSSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If

        If Val(Blowfish.DecryptString(GetSetting("LMS", "MSSQL", "SSPI", Blowfish.EncryptString("0", myKey, True)), myKey, True)) = 1 Then
            DBConnectionString = "Provider=" & DBProvider & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
        Else
            DBConnectionString = "Provider=" & DBProvider & ";Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
        End If
End Select
End Sub

Public Sub setFormColors(myForm As Form)
Dim ctr As Integer
On Error Resume Next
    myForm.fraTitle.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    myForm.lblTitle.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    For ctr = 0 To myForm.fraBody.UBound
        myForm.fraBody(ctr).BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    Next ctr
    myForm.lblStatus.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    For ctr = 0 To myForm.lblText.UBound
        myForm.lblText(ctr).ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    Next ctr
    myForm.msfgResult.BackColorFixed = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    myForm.msfgResult.ForeColorFixed = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    myForm.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
End Sub

Public Function ShowPrintCopy(mDefault As String) As String
With frmPrintCopy
    .wDefaultValue = mDefault
    .Show 1
    ShowPrintCopy = ReturnCopy
End With
End Function
