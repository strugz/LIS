VERSION 5.00
Begin VB.Form frmSpecimenCheckIn 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7020
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   12525
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7020
   ScaleWidth      =   12525
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkPrintBarcode 
      BackColor       =   &H8000000D&
      Caption         =   "Print Barcode on Check In"
      Height          =   405
      Left            =   210
      TabIndex        =   12
      Top             =   5760
      Width           =   3225
   End
   Begin VB.CommandButton cmdBatchDone 
      Caption         =   "Check-In"
      Height          =   435
      Left            =   3540
      TabIndex        =   11
      Top             =   5760
      Width           =   2145
   End
   Begin VB.ListBox lstToCheckIn 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3420
      Left            =   180
      TabIndex        =   9
      Top             =   2070
      Width           =   5535
   End
   Begin VB.OptionButton optBatch 
      Caption         =   "[F2] - Batch"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   2940
      TabIndex        =   8
      Top             =   930
      Visible         =   0   'False
      Width           =   2805
   End
   Begin VB.OptionButton optSingle 
      Caption         =   "Single"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   90
      TabIndex        =   7
      Top             =   930
      Width           =   5655
   End
   Begin VB.TextBox txtCheckoutNote 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   180
      TabIndex        =   5
      Top             =   2430
      Visible         =   0   'False
      Width           =   5535
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   10620
      TabIndex        =   2
      Top             =   6330
      Width           =   1815
   End
   Begin VB.TextBox txtSpecimenID 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   90
      TabIndex        =   1
      Top             =   1470
      Width           =   5685
   End
   Begin VB.Label lblNotice 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Double click to remove an item from the list."
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   210
      TabIndex        =   10
      Top             =   5880
      Width           =   3105
   End
   Begin VB.Label lblCheckout 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHECKOUT NOTE:"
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
      Left            =   180
      TabIndex        =   6
      Top             =   2070
      Visible         =   0   'False
      Width           =   2220
   End
   Begin VB.Label lblLog 
      BackColor       =   &H00FFFFFF&
      Height          =   5355
      Left            =   5820
      TabIndex        =   4
      Top             =   930
      Width           =   6615
   End
   Begin VB.Label lblStatus 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   1935
      Left            =   150
      TabIndex        =   3
      Top             =   3390
      Width           =   5595
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H8000000D&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   4305
      Left            =   120
      Top             =   1980
      Width           =   5655
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Specimen Check In"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   30
      TabIndex        =   0
      Top             =   240
      Width           =   12465
      WordWrap        =   -1  'True
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   885
      Left            =   -90
      Top             =   0
      Width           =   12885
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H006B4B01&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      FillColor       =   &H006B4B01&
      Height          =   6555
      Left            =   0
      Top             =   540
      Width           =   12555
   End
End
Attribute VB_Name = "frmSpecimenCheckIn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal X1 As Long, _
ByVal Y1 As Long, _
ByVal X2 As Long, _
ByVal Y2 As Long, _
ByVal X3 As Long, _
ByVal Y3 As Long) As Long

Private Declare Function SetWindowRgn _
Lib "user32" (ByVal hWnd As Long, _
ByVal hRgn As Long, _
ByVal bRedraw As Boolean) As Long
Private Declare Function GetClassLong Lib "user32" Alias "GetClassLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLong Lib "user32" Alias "SetClassLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Const CS_DROPSHADOW As Long = &H20000
Private Const GCL_STYLE     As Long = -26
Private mSampleID As String

Private Sub ApplyDropShadow(ByVal hWnd As Long)
    Call SetClassLong(hWnd, GCL_STYLE, GetClassLong(hWnd, GCL_STYLE) Or CS_DROPSHADOW)
End Sub

Public Sub CreateRoundRectFromWindow(ByRef oWindow As Object)
Dim lRight As Long
Dim lBottom As Long
Dim hRgn As Long

With oWindow
lRight = .Width / Screen.TwipsPerPixelX
lBottom = .Height / Screen.TwipsPerPixelY
hRgn = CreateRoundRectRgn(0, 0, lRight, lBottom, 40, 40)
SetWindowRgn .hWnd, hRgn, True
End With
End Sub


Private Sub chkPrintBarcode_Click()
SaveSetting "LMS", "CheckIn", "PrintOnCheckIN", CStr(chkPrintBarcode.Value)
End Sub

Private Sub cmdCancel_Click()
    ReturnValue = mSampleID
    Unload Me
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF5 Then
        frmSpecimenCheckOut.Show 1, mdiMain
    ElseIf KeyCode = vbKeyF1 Then
        optSingle.Value = True
    ElseIf KeyCode = vbKeyF2 Then
'        optBatch.Value = True
    End If
    
End Sub

Private Sub Form_Load()
'    setFormColors Me
    Unload frmSpecimenCheckOut
    mSampleID = ""
    ReturnValue = ""
'    CreateRoundRectFromWindow Me
    Call ApplyDropShadow(Me.hWnd)
    Shape1.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    Label2.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    If txtSpecimenID.Visible Then txtSpecimenID.SetFocus
    lblStatus.Caption = "Please Enter Sample Number"
    Label2.Caption = "SPECIMEN CHECK-IN (" & WorkStationLocation & ")"
    If GetSetting("LMS", "CHECKIN", "MODE", "SINGLE") = "SINGLE" Then
        optSingle.Value = True
    Else
        optBatch.Value = True
    End If
    optBatch.Enabled = False
    chkPrintBarcode.Value = Val(GetSetting("LMS", "CheckIn", "PrintOnCheckIN", "0"))
End Sub

Private Sub optBatch_Click()
    SaveSetting "LMS", "CHECKIN", "MODE", "BATCH"
    SetMode "BATCH"
    If txtSpecimenID.Visible And txtSpecimenID.Enabled Then txtSpecimenID.SetFocus
End Sub

Private Sub optSingle_Click()
    SaveSetting "LMS", "CHECKIN", "MODE", "SINGLE"
    SetMode "SINGLE"
    If txtSpecimenID.Visible And txtSpecimenID.Enabled Then txtSpecimenID.SetFocus
End Sub

Private Sub txtSpecimenID_KeyDown(KeyCode As Integer, Shift As Integer)
Dim arrReqID() As String
Dim tSpecimen As String
Dim rstTemp As adodb.Recordset
On Error GoTo errFound
If KeyCode = vbKeyReturn And Len(Trim(txtSpecimenID.Text)) Then
    If optSingle.Value Then
        If InStr(txtSpecimenID.Text, "-") > 0 Then
            arrReqID = Split(txtSpecimenID.Text, "-")
            If UBound(arrReqID) = 1 Then
                If Len(Trim(WorkStationLocation)) > 0 Then
                    Set rstTemp = myConnection.Execute("sp_SpecimenStatus_Select '" & Replace(arrReqID(0), "'", "''") & "'")
                    If rstTemp.RecordCount > 0 Then
                        If Trim(rstTemp.Fields("RequestHospReqID") & "") = Trim(arrReqID(0)) And Len(Trim(rstTemp.Fields("RVSampleID") & "")) = 0 Then
                            tSpecimen = HostRE.CheckInSample(Trim(rstTemp.Fields("RequestID") & ""), Trim(rstTemp.Fields("RVSectionID") & ""), Trim(rstTemp.Fields("Specimen") & ""), UserID)
                            If Len(Trim(tSpecimen)) > 0 Then
                                lblStatus.Caption = "Barcode Generated: " & tSpecimen
                                lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm:ss: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                                If Len(mSampleID) = 0 Then
                                    mSampleID = tSpecimen
                                Else
                                    mSampleID = mSampleID & "|" & tSpecimen
                                End If
                                txtSpecimenID.Text = ""
                            Else
                                lblStatus.Caption = "Invalid Request: " & txtSpecimenID.Text
                                txtSpecimenID.Text = ""
                            End If
                            tSpecimen = ""
                        ElseIf Len(Trim(rstTemp.Fields("RVSampleID") & "")) > 0 And Trim(rstTemp.Fields("RVSampleID") & "") = Trim(arrReqID(0)) Then
                            lblStatus.Caption = ProcessSampleID(Trim(rstTemp.Fields("RVSampleID") & ""), "CHECKIN", arrReqID(1))
                            If Right(lblStatus.Caption, 12) = "succesfully." Then
                                lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                                If Len(mSampleID) = 0 Then
                                    mSampleID = Trim(rstTemp.Fields("RVSampleID") & "")
                                Else
                                    mSampleID = mSampleID & "|" & Trim(rstTemp.Fields("RVSampleID") & "")
                                End If
                                SaveRequestToSpooler
                                If chkPrintBarcode.Value = 1 Then
                                    HostRE.PrintBarcode mSampleID, "1"
                                End If
                            Else
                                lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                            End If
                            txtSpecimenID.Text = ""
                        End If
                    Else
                        lblStatus.Caption = "Invalid Request or Already Checked In: " & txtSpecimenID.Text
                        lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm:ss: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                        txtSpecimenID.Text = ""
                    End If
                Else
                    lblStatus.Caption = "Location not set. Cannot Check In Sample."
                End If
            ElseIf UBound(arrReqID) >= 2 Then
                tSpecimen = HostRE.CheckInSample(arrReqID(0), arrReqID(1), arrReqID(2), UserID)
                If Len(Trim(tSpecimen)) > 0 Then
                    lblStatus.Caption = "Barcode Generated: " & tSpecimen
                    lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm:ss: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                    If Len(mSampleID) = 0 Then
                        mSampleID = tSpecimen
                    Else
                        mSampleID = mSampleID & "|" & tSpecimen
                    End If
                    txtSpecimenID.Text = ""
                Else
                    lblStatus.Caption = "Invalid Request: " & txtSpecimenID.Text
                    txtSpecimenID.Text = ""
                End If
                tSpecimen = ""
            Else
                lblStatus.Caption = "Invalid Request: " & txtSpecimenID.Text
                txtSpecimenID.Text = ""
            End If
        Else
            If Len(Trim(WorkStationLocation)) > 0 Then
                Set rstTemp = myConnection.Execute("sp_SpecimenStatus_Select '" & Replace(txtSpecimenID.Text, "'", "''") & "'")
                If rstTemp.RecordCount > 0 Then
                    If Trim(rstTemp.Fields("RequestHospReqID") & "") = Trim(txtSpecimenID.Text) And Len(Trim(rstTemp.Fields("RVSampleID") & "")) = 0 Then
                        tSpecimen = HostRE.CheckInSample(Trim(rstTemp.Fields("RequestID") & ""), Trim(rstTemp.Fields("RVSectionID") & ""), Trim(rstTemp.Fields("Specimen") & ""), UserID)
                        If Len(Trim(tSpecimen)) > 0 Then
                            lblStatus.Caption = "Barcode Generated: " & tSpecimen
                            lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm:ss: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                            If Len(mSampleID) = 0 Then
                                mSampleID = tSpecimen
                            Else
                                mSampleID = mSampleID & "|" & tSpecimen
                            End If
                            txtSpecimenID.Text = ""
                        Else
                            lblStatus.Caption = "Invalid Request: " & txtSpecimenID.Text
                            txtSpecimenID.Text = ""
                        End If
                        tSpecimen = ""
                    ElseIf Len(Trim(rstTemp.Fields("RVSampleID") & "")) > 0 And Trim(rstTemp.Fields("RVSampleID") & "") = Trim(txtSpecimenID.Text) Then
                        lblStatus.Caption = ProcessSampleID(Trim(rstTemp.Fields("RVSampleID") & ""), "CHECKIN")
                        If Right(lblStatus.Caption, 12) = "succesfully." Then
                            lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                            If Len(mSampleID) = 0 Then
                                mSampleID = Trim(rstTemp.Fields("RVSampleID") & "")
                            Else
                                mSampleID = mSampleID & "|" & Trim(rstTemp.Fields("RVSampleID") & "")
                            End If
                            SaveRequestToSpooler
                            If chkPrintBarcode.Value = 1 Then
                                HostRE.PrintBarcode Trim(rstTemp.Fields("RVSampleID") & ""), "1"
                            End If
                        Else
                            lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                        End If
                        txtSpecimenID.Text = ""
                    End If
                Else
                    lblStatus.Caption = "Invalid Request or Already Checked In: " & txtSpecimenID.Text
                    lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm:ss: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
                    txtSpecimenID.Text = ""
                End If
            Else
                lblStatus.Caption = "Location not set. Cannot Check In Sample."
            End If
        End If
    Else
'    Set rstTemp = myConnection.Execute("sp_SpecimenCheckIn_Batch '" & txtSpecimenID.Text & "'")
    
    End If
End If
lblLog.Caption = Left(lblLog.Caption, 5000)
errFound:
    If Err.Number <> 0 Then
        lblStatus.Caption = Err.Number & ": " & Err.Description
        lblLog.Caption = Format(Now, "yyyy-MM-dd HH:mm:ss: ") & lblStatus.Caption & vbCrLf & lblLog.Caption
        txtSpecimenID.Text = ""
        Err.Clear
    End If
End Sub

Private Sub txtSpecimenID_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub SetMode(mMode As String)
If mMode = "SINGLE" Then
    lstToCheckIn.Visible = False
    lblNotice.Visible = False
    cmdBatchDone.Visible = False
Else
    lstToCheckIn.Visible = True
    lblNotice.Visible = True
    cmdBatchDone.Visible = True
End If
End Sub
