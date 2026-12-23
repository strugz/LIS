VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5760
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14355
   LinkTopic       =   "Form1"
   ScaleHeight     =   5760
   ScaleWidth      =   14355
   StartUpPosition =   3  'Windows Default
   Begin RichTextLib.RichTextBox Text2 
      Height          =   5475
      Left            =   150
      TabIndex        =   1
      Top             =   150
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   9657
      _Version        =   393217
      Enabled         =   -1  'True
      TextRTF         =   $"Form1.frx":0000
   End
   Begin VB.TextBox Text1 
      Height          =   2505
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   0
      Text            =   "Form1.frx":008C
      Top             =   210
      Visible         =   0   'False
      Width           =   3765
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Function HexToString(ByVal HexToStr As String) As String
Dim strTemp   As String
Dim strReturn As String
Dim mValues As Integer
Dim I         As Long
    For I = 1 To Len(HexToStr) Step 2
        mValues = Val("&H" & Mid$(HexToStr, I, 2))
        Select Case mValues
            Case 0
            Case Else
                strTemp = Chr$(Val("&H" & Mid$(HexToStr, I, 2)))
                strReturn = strReturn & strTemp
        End Select
    Next I
    strReturn = Replace(strReturn, Chr(15) & Chr(12), "")
    strReturn = Replace(strReturn, Chr(6) & Chr(5), "e")
    strReturn = Replace(strReturn, Chr(6) & Chr(12), "l")
    strReturn = Replace(strReturn, Chr(6) & Chr(1), "a")
    strReturn = Replace(strReturn, Chr(6) & Chr(15), "o")
    strReturn = Replace(strReturn, ">", ">" & vbCrLf)
    HexToString = strReturn
End Function

Public Function TrimIrisData(myStr As String) As String
Dim mStart As Integer
Dim mLen As Integer
mLen = 0
mStart = InStr(1, myStr, Chr(2)) + 2
mLen = Len(myStr) - mStart
TrimIrisData = Mid(myStr, mStart)
Debug.Print Len(TrimIrisData)
End Function

Public Function DecryptIrisData(myStr As String) As String
Dim ctr As Integer
Dim arrStr() As String
Dim strTemp As String
strTemp = ""
If InStr(1, myStr, Chr(23)) > 0 Then
    arrStr = Split(myStr, Chr(23))
    For ctr = 0 To UBound(arrStr)
        strTemp = strTemp & HexToString(TrimIrisData(arrStr(ctr)))
    Next ctr
End If
DecryptIrisData = strTemp
End Function

Private Sub Form_Load()
    Text2.Text = DecryptIrisData(Text1.Text)
End Sub
