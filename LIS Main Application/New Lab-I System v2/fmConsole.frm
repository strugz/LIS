VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmConsole 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "LMS Console"
   ClientHeight    =   6975
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10320
   ClipControls    =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6975
   ScaleWidth      =   10320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCommand 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   270
      TabIndex        =   3
      Top             =   6630
      Width           =   9945
   End
   Begin RichTextLib.RichTextBox rtbRcvDisplay 
      Height          =   6525
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   10305
      _ExtentX        =   18177
      _ExtentY        =   11509
      _Version        =   393217
      BackColor       =   0
      Enabled         =   -1  'True
      HideSelection   =   0   'False
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      Appearance      =   0
      TextRTF         =   $"fmConsole.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   ">"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   240
      Left            =   120
      TabIndex        =   2
      Top             =   6630
      Width           =   120
   End
   Begin VB.Label Label1 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Height          =   435
      Left            =   0
      TabIndex        =   1
      Top             =   6540
      Width           =   10305
   End
End
Attribute VB_Name = "frmConsole"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Activate()
If txtCommand.Visible Then txtCommand.SetFocus
End Sub

Private Sub Form_Load()
    rtbRcvDisplay.BackColor = vbBlack
    rtbRcvDisplay.SelStart = 0
    rtbRcvDisplay.SelColor = vbWhite
End Sub

Private Sub txtCommand_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    consoleCmd txtCommand.Text
    txtCommand.Text = ""
End If
If Shift = 1 And KeyCode = vbKeyF12 Then
    If txtCommand.PasswordChar = "*" Then txtCommand.PasswordChar = "" Else txtCommand.PasswordChar = "*"
End If
If KeyCode = vbKeyEscape Then Unload Me
End Sub

Private Sub consoleCmd(myCommand As String)
Dim mCommand As String
Dim ctr As Integer
Dim mParseCommand() As String
Dim tempStr As String
Dim mLine As String
On Error GoTo errfound
tempStr = Replace(myCommand, "  ", " ")
tempStr = Replace(myCommand, "  ", " ")
mParseCommand = Split(tempStr, " ")
mCommand = Trim(UCase(mParseCommand(0)))
displayresults "> " & myCommand
Select Case mCommand
    Case "CLS"
        displayresults "", True
    Case "VER"
        displayresults App.Title
        displayresults "Standard Edition"
        displayresults "VERSION: " & App.Major & "." & App.Minor & "." & App.Revision
        displayresults "Marsman Drysdale Medical Products, Inc."
    Case "HELP"
            displayresults "Available Commands"
            displayresults "------------------"
            displayresults "CLS - Clear Screen"
            displayresults "VER - Application Version"
            displayresults "HELP - Display Available Commands"
            displayresults "SETTINGS - Diplay Settings"
            displayresults "DEBUG - Comset Debug Mode"
            displayresults "IPLIST - Display Available IP"
            displayresults "DBLOG - Log Database Execution"
            displayresults "REPORTVERSION - Display Reportviewer Version"
            displayresults "BIND - Bind IP for UDP"
            displayresults "------------------"
    Case "SETTINGS"
        displayresults "Diff Count Total: " & GetSetting("LMS", "Settings", "DiffCount", "1")
        displayresults "Database: " & DBDatabase
    Case "DEBUG"
        If Val(GetSetting("ComSet", "Settings", "DebugMode", "0")) = 1 Then
            SaveSetting "ComSet", "Settings", "DebugMode", "0"
            displayresults "Debug Mode Off"
        Else
            SaveSetting "ComSet", "Settings", "DebugMode", "1"
            displayresults "Debug Mode On"
        End If
    Case "IPLIST"
        displayresults getIP
    Case "DBLOG"
        If UBound(mParseCommand) >= 1 Then
            If UCase(mParseCommand(1)) = "ON" Then
                If GetSetting("LMS", "Settings", "DBLogger", "OFF") = "OFF" Then
                    SaveSetting "LMS", "Settings", "DBLogger", "ON"
                    displayresults "Database Logger Started..."
                    If Len(Trim(Dir(App.Path & "\DBLogger.txt"))) > 0 Then
                        Kill App.Path & "\DBLogger.txt"
                    End If
                    mdiMain.SetDBLogger
                Else
                    displayresults "Database Logger has already started..."
                End If
            ElseIf UCase(mParseCommand(1)) = "OFF" Then
                If GetSetting("LMS", "Settings", "DBLogger", "OFF") = "ON" Then
                    SaveSetting "LMS", "Settings", "DBLogger", "OFF"
                    displayresults "Database Logger Stopped..."
                Else
                    displayresults "Database Logger has already stopped..."
                End If
                mdiMain.SetDBLogger
            Else
                displayresults "DBLOG Syntax Error"
            End If
        ElseIf UBound(mParseCommand) = 0 Then
            displayresults "Database Logger Status: " & GetSetting("LMS", "Settings", "DBLogger", "OFF")
            displayresults "Usage: DBLOG [ON/OFF]"
        End If
    Case "QUIT", "EXIT", "CLOSE", "SARADO"
        Unload Me
    Case "REPORTVERSION"
        displayresults "REPORTS VERSION: " & HostSA.GetReportVersion
    Case Else
        If Mid(Trim(mCommand), 1, 4) = "SEND" Then
            If Len(getStringData(mCommand, "SEND", "", 1)) > 0 Then
                SendWSRequest "MESS|" & WorkStationName & "|ALL|" & UserID & "|" & getUserDisplayName(True) & "|" & Trim(getStringData(mCommand, "SEND", "", 1)) & "|" & GetStringMessage(myCommand)
            End If
        ElseIf Mid(Trim(mCommand), 1, 4) = "BIND" Then
            tempStr = Replace(tempStr, "    ", " ")
            tempStr = Replace(tempStr, "   ", " ")
            tempStr = Replace(tempStr, "  ", " ")
            tempStr = Replace(tempStr, ",", "|")
            tempStr = Replace(tempStr, " ", "|")
            mParseCommand = Split(tempStr, "|")
            If UBound(mParseCommand) = 1 Then
                If mParseCommand(1) = "AUTO" Then
                    mLine = "DELETEAUTO"
                    DeleteSetting "LMS", "Communication", "LOCALPORT"
                    DeleteSetting "LMS", "Communication", "LOCALIP"
                    displayresults "Switched to Auto Bind."
                    mdiMain.wsBroadcast.Bind mdiMain.wsBroadcast.LocalPort, mdiMain.wsBroadcast.LocalIP
                    displayresults "BIND to " & mdiMain.wsBroadcast.LocalPort & ", " & mdiMain.wsBroadcast.LocalIP & "."
                    mLine = ""
                Else
                    mdiMain.wsBroadcast.Close
                    mdiMain.wsBroadcast.Bind mParseCommand(1)
                    displayresults "BIND to " & mParseCommand(1) & " successful."
                    SaveSetting "LMS", "Communication", "LOCALPORT", mParseCommand(1)
                End If
            ElseIf UBound(mParseCommand) > 1 Then
                mdiMain.wsBroadcast.Close
                mdiMain.wsBroadcast.Bind mParseCommand(1), mParseCommand(2)
                displayresults "BIND to " & mParseCommand(1) & ", " & mParseCommand(2) & " successful."
                SaveSetting "LMS", "Communication", "LOCALPORT", mParseCommand(1)
                SaveSetting "LMS", "Communication", "LOCALIP", mParseCommand(2)
            ElseIf UBound(mParseCommand) = 0 Or UBound(mParseCommand) = -1 Then
                If GetSetting("LMS", "Communication", "LOCALPORT", "AUTOBIND") = "AUTOBIND" And _
                    GetSetting("LMS", "Communication", "LOCALIP", "AUTOBIND") = "AUTOBIND" Then
                        displayresults "STATUS: AUTO BIND"
                        displayresults "BIND to " & mdiMain.wsBroadcast.LocalPort & ", " & mdiMain.wsBroadcast.LocalIP & "."
                Else
                    displayresults "STATUS: MANUAL BIND"
                    displayresults "BIND to " & GetSetting("LMS", "Communication", "LOCALPORT", mdiMain.wsBroadcast.LocalPort) & ", " & GetSetting("LMS", "Communication", "LOCALIP", mdiMain.wsBroadcast.LocalIP) & "."
                End If
                displayresults "USAGE:"
                displayresults "BIND AUTO"
                displayresults "BIND [PORT NUMBER]"
                displayresults "BIND [PORT NUMBER],[LOCAL IP]"
            End If
        Else
            If Len(Trim(mCommand)) > 0 Then displayresults "UNKNOWN COMMAND"
        End If
End Select
errfound:
    If Err.Number <> 0 Then
        Select Case mLine
            Case "DELETEAUTO"
                Err.Clear
                Resume Next
            Case Else
                displayresults "Error: " & Err.Number & ": " & Err.Description
        End Select
    End If
End Sub

Private Sub displayresults(Optional displayText As String = "", Optional Clear As Boolean = False, Optional NoLF As Boolean = False)
On Error GoTo errfound
If Clear Then
    rtbRcvDisplay.Text = ""
Else
    If Len(Trim(displayText)) > 0 Then
        rtbRcvDisplay.Text = rtbRcvDisplay.Text & displayText & IIf(NoLF, "", vbCrLf)
    Else
        rtbRcvDisplay.Text = rtbRcvDisplay.Text & displayText & IIf(NoLF, "", vbCrLf)
    End If
End If
rtbRcvDisplay.SelStart = 0
rtbRcvDisplay.SelLength = Len(rtbRcvDisplay.Text)
rtbRcvDisplay.SelColor = vbWhite
rtbRcvDisplay.SelStart = Len(rtbRcvDisplay.Text)
errfound:
    If Err.Number <> 0 Then
        displayresults "", True
        Resume Next
    End If
End Sub

Private Sub txtCommand_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub
