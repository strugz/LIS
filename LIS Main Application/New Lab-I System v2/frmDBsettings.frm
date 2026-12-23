VERSION 5.00
Begin VB.Form frmDBsettings 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Database Settings"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   225
   ClientWidth     =   3825
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   FillColor       =   &H8000000F&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   3825
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame frmStandAloneCheck 
      Height          =   4515
      Left            =   60
      TabIndex        =   24
      Top             =   750
      Width           =   3675
      Begin VB.CommandButton cmdCheck 
         Caption         =   "Check Prerequisites"
         Height          =   435
         Left            =   120
         TabIndex        =   31
         Top             =   1230
         Width           =   3375
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "SQL SERVER NATIVE CLIENT 11.0"
         Height          =   210
         Left            =   390
         TabIndex        =   30
         Top             =   870
         Width           =   2490
      End
      Begin VB.Label lblText 
         Caption         =   "="
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   18
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   315
         Index           =   8
         Left            =   60
         TabIndex        =   29
         Top             =   780
         Width           =   315
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "CRYSTAL REPORTS 8.5"
         Height          =   210
         Left            =   390
         TabIndex        =   28
         Top             =   570
         Width           =   1755
      End
      Begin VB.Label lblText 
         Caption         =   "="
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   18
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   315
         Index           =   7
         Left            =   60
         TabIndex        =   27
         Top             =   480
         Width           =   315
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "SQL SERVER LOCAL DB"
         Height          =   210
         Left            =   390
         TabIndex        =   26
         Top             =   270
         Width           =   1800
      End
      Begin VB.Label lblText 
         Caption         =   "="
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   18
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   315
         Index           =   6
         Left            =   60
         TabIndex        =   25
         Top             =   180
         Width           =   315
      End
   End
   Begin VB.CheckBox chkDefault 
      Caption         =   "Default Profile"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   1110
      Width           =   3585
   End
   Begin VB.TextBox txtProfile 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1080
      TabIndex        =   19
      Top             =   750
      Width           =   2625
   End
   Begin VB.ComboBox cboProfile 
      Height          =   330
      ItemData        =   "frmDBsettings.frx":0000
      Left            =   120
      List            =   "frmDBsettings.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   390
      Width           =   3585
   End
   Begin VB.CommandButton cmdTest 
      Caption         =   "Test"
      Height          =   405
      Left            =   150
      TabIndex        =   6
      Top             =   5400
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   405
      Left            =   2610
      TabIndex        =   8
      Top             =   5400
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   405
      Left            =   1380
      TabIndex        =   7
      Top             =   5400
      Width           =   1095
   End
   Begin VB.Frame fraBody 
      Caption         =   "CONNECTION SETTINGS"
      ForeColor       =   &H00FFFFFF&
      Height          =   2835
      Index           =   1
      Left            =   90
      TabIndex        =   10
      Top             =   2430
      Width           =   3615
      Begin VB.ComboBox cboProvider 
         Height          =   330
         Left            =   1110
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   390
         Width           =   2385
      End
      Begin VB.CheckBox chkSSPI 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "SSPI"
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   540
         TabIndex        =   21
         Top             =   2400
         Width           =   2955
      End
      Begin VB.TextBox txtUsername 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         TabIndex        =   2
         Top             =   810
         Width           =   2385
      End
      Begin VB.TextBox txtPassword 
         Appearance      =   0  'Flat
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1110
         PasswordChar    =   "*"
         TabIndex        =   3
         Top             =   1200
         Width           =   2385
      End
      Begin VB.TextBox txtDatabase 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         TabIndex        =   4
         Top             =   1590
         Width           =   2385
      End
      Begin VB.TextBox txtSchema 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         TabIndex        =   5
         Top             =   1980
         Width           =   2385
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Provider:"
         Height          =   210
         Index           =   0
         Left            =   450
         TabIndex        =   23
         Top             =   450
         Width           =   645
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Database:"
         Height          =   210
         Index           =   3
         Left            =   360
         TabIndex        =   14
         Top             =   1620
         Width           =   735
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Password:"
         Height          =   210
         Index           =   2
         Left            =   300
         TabIndex        =   13
         Top             =   1260
         Width           =   795
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "User Name:"
         Height          =   210
         Index           =   1
         Left            =   270
         TabIndex        =   12
         Top             =   870
         Width           =   840
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Schema:"
         Height          =   210
         Index           =   4
         Left            =   450
         TabIndex        =   11
         Top             =   2010
         Width           =   630
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      Caption         =   "SERVER NAME"
      ForeColor       =   &H00FFFFFF&
      Height          =   885
      Index           =   0
      Left            =   60
      TabIndex        =   9
      Top             =   1470
      Width           =   3675
      Begin VB.TextBox txtServerName 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   210
         TabIndex        =   1
         Top             =   270
         Width           =   3255
      End
   End
   Begin VB.ComboBox cboServerType 
      Height          =   330
      Left            =   1290
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1800
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Profile Name:"
      Height          =   210
      Index           =   5
      Left            =   120
      TabIndex        =   18
      Top             =   810
      Width           =   945
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DATABASE PROFILE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   690
      TabIndex        =   16
      Top             =   60
      Width           =   2475
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SERVER TYPE:"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   120
      TabIndex        =   15
      Top             =   1830
      Visible         =   0   'False
      Width           =   1095
   End
End
Attribute VB_Name = "frmDBsettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private EditingProfile As String
Private DefaultProfile As String
Private Const REG_SZ As Long = 1 'REG_SZ represents a fixed-length text string.
Private Const REG_BINARY As Long = 3
Private Const REG_DWORD As Long = 4 'REG_DWORD represents data by a number that is 4 bytes long.

Private Const HKEY_CLASSES_ROOT = &H80000000 'The information stored here ensures that the correct program opens when you open a file by using Windows Explorer.
Private Const HKEY_CURRENT_USER = &H80000001 'Contains the root of the configuration information for the user who is currently logged on.
Private Const HKEY_LOCAL_MACHINE = &H80000002 'Contains configuration information particular to the computer (for any user).
Private Const HKEY_USERS = &H80000003 'Contains the root of all user profiles on the computer.

'Return values for all registry functions
Private Const ERROR_SUCCESS = 0
Private Const ERROR_NONE = 0

Private Const KEY_QUERY_VALUE = &H1 'Required to query the values of a registry key.
Private Const KEY_ALL_ACCESS = &H3F 'Combines the STANDARD_RIGHTS_REQUIRED, KEY_QUERY_VALUE, KEY_SET_VALUE, KEY_CREATE_SUB_KEY, KEY_ENUMERATE_SUB_KEYS, KEY_NOTIFY, and KEY_CREATE_LINK access rights.

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueExString Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegQueryValueExLong Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Long, lpcbData As Long) As Long
Private Declare Function RegQueryValueExNULL Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As Long, lpcbData As Long) As Long
Private Declare Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, ByVal cbName As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, lpData As Any, ByVal cbData As Long) As Long
Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long


Private Enum regkeyFolder
   CLASSES_ROOT = &H80000000
   Current_User = &H80000001
   Local_Machine = &H80000002
   Users = &H80000003
End Enum

Private Enum regkeyDType
   dt_String = 1
   dt_Binary = 3
   dt_DWord = 4
End Enum

Function QueryValueEx(ByVal lhKey As Long, ByVal szValueName As String, vValue As Variant) As Long
       
       Dim Data As Long
       Dim retval As Long 'Return value of RegQuery functions
       Dim lType As Long 'Determine data type of present data
       Dim lValue As Long 'Long value
       Dim sValue As String 'String value

       On Error GoTo QueryValueExError

       ' Determine the size and type of data to be read
       retval = RegQueryValueExNULL(lhKey, szValueName, 0&, lType, 0&, Data)
       
       If retval <> ERROR_NONE Then Error 5

       Select Case lType
           ' Determine strings
           Case REG_SZ:
               sValue = String(Data, 0)

               retval = RegQueryValueExString(lhKey, szValueName, 0&, lType, sValue, Data)
               
               If retval = ERROR_NONE Then
                   vValue = Left$(sValue, Data - 1)
               Else
                   vValue = Empty
               End If
               
           ' Determine DWORDS
           Case REG_DWORD:
               retval = RegQueryValueExLong(lhKey, szValueName, 0&, lType, lValue, Data)
               
               If retval = ERROR_NONE Then vValue = lValue
           
           Case Else
               'all other data types not supported
               retval = -1
       End Select
    
QueryValueExError:
       QueryValueEx = retval
       Exit Function

End Function

Private Function QueryValue(myKey1 As regkeyFolder, sKeyName As String, sValueName As String) As String
       
  Dim lRetVal As Long         'result of the API functions
  Dim hKey As Long         'handle of opened key
  Dim vValue As Variant      'setting of queried value

  lRetVal = RegOpenKeyEx(myKey1, sKeyName, 0, KEY_QUERY_VALUE, hKey) 'Open Key to Query a value
  lRetVal = QueryValueEx(hKey, sValueName, vValue) 'Query (determine) the value stored

  QueryValue = vValue 'Set the Form's Caption to whatever text was stored
  RegCloseKey (hKey) 'Close the Key
       
End Function

Private Sub fillcboServerType()
With cboServerType
    .AddItem "LOCAL DATABASE"
    .AddItem "MSSQL SERVER"
    .AddItem "ORACLE"
    .AddItem "MYSQL SERVER"
End With
End Sub

Private Sub cboProfile_Change()
    lblText(6).ForeColor = &HC0C0C0
    lblText(7).ForeColor = &HC0C0C0
    lblText(8).ForeColor = &HC0C0C0
    cboProfile_Click
End Sub

Private Sub cboProfile_Click()
If Left(cboProfile.Text, 10) = "AUTOSERVER" Then
    EditMode False
    SetValues ""
    chkDefault.Enabled = True
    txtProfile.Enabled = False
Else
    Select Case cboProfile.Text
         Case "[CREATE NEW PROFILE]"
            EditMode True
            SetValues ""
            frmStandAloneCheck.Visible = False
         Case "[STANDALONE]", "[STANDALONE]-[DEFAULT]"
            EditMode False
            SetValues ""
            txtProfile.Text = "[STANDALONE]"
            chkDefault.Value = 0
            txtServerName.Text = "(LOCALDB)\MSSQLLOCALDB"
            txtUsername.Text = ""
            txtPassword.Text = ""
            txtDatabase.Text = "LABORATORY"
            txtSchema.Text = ""
            chkSSPI.Value = 1
            frmStandAloneCheck.Visible = True
         Case Else
            EditMode True
            SetValues ""
            SetValues Replace(cboProfile.Text, "-[DEFAULT]", "")
            frmStandAloneCheck.Visible = False
    End Select
End If
End Sub

Private Sub EditMode(Edit As Boolean)
If Edit Then
    fraBody(0).Enabled = True
    fraBody(1).Enabled = True
    chkSSPI.Enabled = True
    txtProfile.Enabled = True
    chkDefault.Enabled = True
    cmdSave.Enabled = True
    cmdSave.Caption = "SAVE"
Else
    fraBody(0).Enabled = False
    fraBody(1).Enabled = False
    chkSSPI.Enabled = False
    txtProfile.Enabled = False
    chkDefault.Enabled = False
End If
End Sub

Private Sub SetValues(mValue As String)
Dim ProfileNames As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
If Len(Trim(mValue)) = 0 Then
    txtProfile.Text = ""
    chkDefault.Value = 0
    txtServerName.Text = ""
    txtUsername.Text = ""
    txtPassword.Text = ""
    txtDatabase.Text = ""
    txtSchema.Text = ""
Else
    If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
        ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", Blowfish.EncryptString("", myKey, True)), myKey, True)
    Else
        ProfileNames = ""
    End If
    If Len(Trim(ProfileNames)) > 0 Then
        arrProfile = Split(ProfileNames, "|")
        For ctr = 0 To UBound(arrProfile)
            If InStr(1, arrProfile(ctr), "^") > 0 Then
                arrProfileVal = Split(arrProfile(ctr), "^")
                If Trim(arrProfileVal(0)) = Trim(mValue) Then
                    txtProfile.Text = arrProfileVal(0)
                    EditingProfile = txtProfile.Text
                    txtServerName.Text = arrProfileVal(1)
                    txtUsername.Text = arrProfileVal(2)
                    txtPassword.Text = arrProfileVal(3)
                    txtDatabase.Text = arrProfileVal(4)
                    txtSchema.Text = arrProfileVal(5)
                    chkSSPI.Value = Val(arrProfileVal(6))
                    If DefaultProfile = arrProfileVal(0) Then
                        chkDefault.Value = 1
                    Else
                        chkDefault.Value = 0
                    End If
                    If UBound(arrProfileVal) > 7 Then
                        findCboIndex cboProvider, arrProfileVal(8)
                    Else
                        cboProvider.ListIndex = 0
                    End If
                    Exit For
                End If
            End If
        Next ctr
    End If
End If
End Sub



Private Sub cboServerType_Click()
Dim tempStr As String
Select Case cboServerType.Text
    Case "LOCAL DATABASE"
        fraBody(1).Caption = "LOCAL DATABASE"
        txtUsername.Text = ""
        txtPassword.Text = ""
        txtDatabase.Text = ""
        txtServerName.Text = ""
        txtSchema.Text = ""
        txtUsername.Enabled = False
        txtPassword.Enabled = False
        txtDatabase.Enabled = False
        fraBody(0).Enabled = False
        fraBody(1).Enabled = False
        txtSchema.Enabled = False
    Case "MSSQL SERVER"
        fraBody(1).Caption = "SQL SERVER CONNECTION SETTINGS"
        tempStr = GetSetting("LMS", "MSSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            txtUsername = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtUsername = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            txtPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtPassword = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            txtDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            txtServerName.Text = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtServerName.Text = "(LOCAL)"
        End If
        chkSSPI.Value = Val(Blowfish.DecryptString(GetSetting("LMS", "MSSQL", "SSPI", Blowfish.EncryptString("0", myKey, True)), myKey, True))
        txtUsername.Enabled = True
        txtPassword.Enabled = True
        txtDatabase.Enabled = True
        txtSchema.Enabled = False
        txtSchema.Text = ""
        fraBody(0).Enabled = True
        fraBody(1).Enabled = True
    Case "MYSQL SERVER"
        fraBody(1).Caption = "MYSQL SERVER CONNECTION SETTINGS"
        tempStr = GetSetting("LMS", "MYSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            txtUsername = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtUsername = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            txtPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtPassword = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            txtDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            txtServerName.Text = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtServerName.Text = "(LOCAL)"
        End If
        txtUsername.Enabled = True
        txtPassword.Enabled = True
        txtDatabase.Enabled = True
        txtSchema.Enabled = False
        txtSchema.Text = ""
        fraBody(0).Enabled = True
        fraBody(1).Enabled = True
    Case "ORACLE"
        fraBody(1).Caption = "ORACLE CONNECTION SETTINGS"
        tempStr = GetSetting("LMS", "ORACLE", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            txtUsername = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtUsername = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            txtPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtPassword = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            txtDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtDatabase = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Schema", "")
        If Len(Trim(tempStr)) > 0 Then
            txtSchema = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtSchema = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            txtServerName.Text = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            txtServerName.Text = "(LOCAL)"
        End If
        
        txtUsername.Enabled = True
        txtPassword.Enabled = True
        txtDatabase.Enabled = True
        fraBody(0).Enabled = True
        txtSchema.Enabled = True
        fraBody(1).Enabled = True
End Select
End Sub

Private Sub cboServerType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub chkSSPI_Click()
If chkSSPI.Value = 1 Then
    txtUsername.Enabled = False
    txtPassword.Enabled = False
Else
    txtUsername.Enabled = True
    txtPassword.Enabled = True
End If
End Sub

Private Sub cmdCheck_Click()
Dim strSQLLocalDB As String
Dim strSQLNCLI As String
Dim strCrystal As String
strSQLLocalDB = QueryValue(Local_Machine, "SOFTWARE\Microsoft\Microsoft SQL Server Local DB\Installed Versions\15.0", "InstanceAPIPath")
strSQLNCLI = QueryValue(Local_Machine, "SOFTWARE\ODBC\ODBCINST.INI\SQL Server Native Client 11.0", "DRIVER")
strCrystal = QueryValue(Local_Machine, "SOFTWARE\WOW6432Node\Seagate Software\Components\ActiveXViewer", "Version")
If Len(Trim(strSQLLocalDB)) > 0 Then
    If Len(Dir(Trim(strSQLLocalDB))) > 0 Then
        lblText(6).ForeColor = &HFF00&
    Else
        lblText(6).ForeColor = &HFF&
    End If
Else
    lblText(6).ForeColor = &HFF&
End If


If Left(strCrystal, 3) = "8,5" Then
    lblText(7).ForeColor = &HFF00&
Else
    lblText(7).ForeColor = &HFF&
End If

If Len(Trim(strSQLNCLI)) > 0 Then
    If Len(Dir(Trim(strSQLNCLI))) > 0 Then
        lblText(8).ForeColor = &HFF00&
    Else
        lblText(8).ForeColor = &HFF&
    End If
Else
    lblText(8).ForeColor = &HFF&
End If

End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
Select Case cboProfile.Text
     Case "[CREATE NEW PROFILE]"
        If Len(Trim(txtProfile.Text)) > 0 Then
            SaveProfile "CREATE", txtProfile.Text
            MsgBox "Settings has been succesfully saved!", vbOKOnly + vbInformation, App.ProductName
        Else
            MsgBox "Cannot save blank profilename.", vbExclamation + vbOKOnly, App.Title
        End If
     Case "[STANDALONE]", "[STANDALONE]-[DEFAULT]"
        SaveSetting "LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString(txtProfile.Text, myKey, True)
        MsgBox "Settings has been succesfully saved!", vbOKOnly + vbInformation, App.ProductName
'        SaveSetting "LMS", "DBSettings", "DefaultProfile", ""
     Case Else
        SaveProfile "UPDATE", txtProfile.Text
        MsgBox "Settings has been succesfully updated!", vbOKOnly + vbInformation, App.ProductName
End Select
'GetDBSettings
'SaveSetting "LMS", "DBSettings", "ServerType", Blowfish2.EncryptString("MSSQL SERVER", myKey, True)
LoadValues
End Sub

Private Sub cmdTest_Click()
On Error GoTo errFound
    OpenConnection
    myConnection.Execute "Select * from tbVersion"
errFound:
    Select Case Err.Number
        Case 3704
            MsgBox "Unable to connect to server."
        Case 0
            MsgBox "Connection OK. Please restart application."
    End Select
CloseConnection
End Sub

Private Sub Form_Load()
    FillCboProvider
    LoadValues
'    fillcboServerType
'    setCBOServer DBServerType
    setFormColors Me
'    Debug.Print QueryValue(Local_Machine, "SOFTWARE\ODBC\ODBCINST.INI\ODBC Drivers", "")
    
End Sub

Private Sub FillCboProvider()
    cboProvider.Clear
    cboProvider.AddItem "SQLOLEDB"
    cboProvider.AddItem "SQLNCLI11.1"
    cboProvider.ListIndex = 1
End Sub

Private Sub LoadValues()
    FillDBProfile
    FindDefault
End Sub

Private Sub FindDefault()
Dim ctr As Integer
On Error Resume Next
With cboProfile
    For ctr = 1 To .ListCount
        .ListIndex = ctr
        If InStr(1, .Text, "-[DEFAULT]") > 0 Then
            Exit For
        End If
    Next ctr
    If InStr(1, .Text, "-[DEFAULT]") = 0 Then
        .ListIndex = 1
    End If
    
End With
End Sub

Private Sub FillDBProfile()
Dim ProfileNames As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
Dim ctr2 As Integer
On Error GoTo errFound
If GetSetting("LMS", "DBSettings", "DefaultProfile", "") = "" Then
    DefaultProfile = "AUTOSERVER"
Else
    DefaultProfile = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True)
End If
With cboProfile
    .Clear
    .AddItem "[CREATE NEW PROFILE]"
    .AddItem "[STANDALONE]"
'    If DefaultProfile = "AUTOSERVER" Then
'        .AddItem "AUTOSERVER" & "-[DEFAULT]"
'        chkDefault.Value = 1
'        chkDefault.Enabled = False
'    Else
''        .AddItem "AUTOSERVER"
'    End If
    If GetSetting("LMS", "DBSettings", "DefaultProfile", "") = "" Then
        txtProfile.Text = ""
    Else
        txtProfile.Text = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True)
    End If
    If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
        ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", ""), myKey, True)
    Else
        ProfileNames = ""
    End If
    If Len(Trim(ProfileNames)) > 0 Then
        arrProfile = Split(ProfileNames, "|")
        For ctr = 0 To UBound(arrProfile)
            If InStr(1, arrProfile(ctr), "^") > 0 Then
                arrProfileVal = Split(arrProfile(ctr), "^")
            End If
            If Len(Trim(arrProfile(ctr))) > 0 Then
                If arrProfileVal(0) = DefaultProfile Then
                    .AddItem arrProfileVal(0) & "-[DEFAULT]"
                Else
'                    If arrProfileVal(0) <> "[STANDALONE]" Then
                        .AddItem arrProfileVal(0)
'                    End If
                End If
            End If
        Next ctr
    End If
    .ListIndex = 1
End With
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 9
                If MsgBox("Do you want to clear old entries?", vbQuestion + vbYesNo + vbDefaultButton2, "Old Entries Detected") = vbYes Then
                    SaveSetting "LMS", "DBSettings", "DefaultProfile", ""
                    SaveSetting "LMS", "DBSettings", "Profiles", ""
                    SaveSetting "LMS", "DBSettings", "ServerType", ""
                End If
            Case Else
                MsgBox Err.Number & ": " & Err.Description
        End Select
    End If
End Sub

Private Sub SaveProfile(mTrans As String, mProfileName As String)
Dim ProfileNames As String
Dim tempProfile As String
Dim tempStr As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
If chkDefault.Value = 0 Then
    If MsgBox("Do you want to set " & mProfileName & " as default database?", vbYesNo + vbQuestion, "Set default database") = vbYes Then
        chkDefault.Value = 1
    End If
End If
If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
    ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", Blowfish.EncryptString("", myKey, True)), myKey, True)
Else
    ProfileNames = ""
End If
tempProfile = mProfileName & "^" & txtServerName.Text & "^" & txtUsername.Text & "^" & txtPassword.Text & "^" & _
                txtDatabase.Text & "^" & txtSchema.Text & "^" & chkSSPI.Value & "^" & chkDefault.Value & "^" & cboProvider.Text
Select Case mTrans
    Case "CREATE"
        If Len(Trim(ProfileNames)) > 0 Then
            SaveSetting "LMS", "DBSettings", "Profiles", Blowfish.EncryptString(ProfileNames & "|" & tempProfile, myKey, True)
        Else
            SaveSetting "LMS", "DBSettings", "Profiles", Blowfish.EncryptString(tempProfile, myKey, True)
        End If
        If chkDefault.Value = 1 Then
            SaveSetting "LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString(txtProfile.Text, myKey, True)
        End If
    Case "UPDATE"
        tempStr = ""
        If Len(Trim(ProfileNames)) > 0 Then
            arrProfile = Split(ProfileNames, "|")
            For ctr = 0 To UBound(arrProfile)
                If InStr(1, arrProfile(ctr), "^") > 0 Then
                    arrProfileVal = Split(arrProfile(ctr), "^")
                    If Trim(arrProfileVal(0)) = Trim(EditingProfile) Then
                        If chkDefault.Value = 1 Then
                            SaveSetting "LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString(txtProfile.Text, myKey, True)
                        End If
                        If Len(tempStr) = 0 Then
                            tempStr = tempProfile
                        Else
                            tempStr = tempStr & "|" & tempProfile
                        End If
                    Else
                        If Len(tempStr) = 0 Then
                            tempStr = arrProfile(ctr)
                        Else
                            tempStr = tempStr & "|" & arrProfile(ctr)
                        End If
                    End If
                Else
                    If chkDefault.Value = 1 Then
                        SaveSetting "LMS", "DBSettings", "DefaultProfile", ""
                    End If
                End If
            Next ctr
            If Len(tempStr) > 0 Then
                SaveSetting "LMS", "DBSettings", "Profiles", Blowfish.EncryptString(tempStr, myKey, True)
            End If
        End If
End Select
End Sub

Private Sub setCBOServer(findString As String)
Dim ctr As Integer
Dim Count As Integer
Dim found As Boolean
found = False
With cboServerType
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = findString Then
            found = True
            Count = .ListIndex
            Exit For
        End If
    Next ctr
    If found Then .ListIndex = Count Else .ListIndex = 0
End With
End Sub

Private Sub txtDatabase_GotFocus()
    Highlight
End Sub

Private Sub txtDatabase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtDatabase_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtPassword_GotFocus()
    Highlight
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtProfile_Change()
If Left(txtProfile.Text, 10) = "AUTOSERVER" And Len(Trim(txtProfile.Text)) = 0 Then
    txtProfile.Enabled = False
Else
    txtProfile.Enabled = True
End If
End Sub

Private Sub txtProfile_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtSchema_GotFocus()
    Highlight
End Sub

Private Sub txtSchema_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtSchema_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtServerName_GotFocus()
    Highlight
End Sub

Private Sub txtServerName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtServerName_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtUsername_GotFocus()
    Highlight
End Sub

Private Sub txtUsername_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub


